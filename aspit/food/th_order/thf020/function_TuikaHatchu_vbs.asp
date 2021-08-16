<!-- function_TuikaHatchu_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : function_TuikaHatchu_vbs.asp
'*  機能概要    : 即受追加発注実行時に使用する関数
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  「Request("strLogName")」→「apstrLogName」 by 吉村
'*              : Rev 17.10.4  No.17_052 食材マスタの中間テーブル構築(s-768) by 鈴木
'*              : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'*              : Rev 21.8.5   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************

Function afExecuteTuikaHatchu(ByVal vCreateDateTime _
                             ,ByVal vTenpoCD _
                             ,ByVal vBumonCD _
                             ,ByVal vZenBumonFlag _
                             ,ByVal vShiiresakiCD _
                             ,ByVal vHaisoBumonCD _
                             ,ByVal vEigyoshoCD _
                             ,ByVal vHaisoPatternCD _
                             ,ByVal vNohinDate _
                             ,ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : afExecuteTuikaHatchu
'*  機能概要    : WH_発注入力更新2014の内容を基に各テーブルの登録更新を行う
'*  引数        : vCreateDateTime   ：作成日時
'*              : vTenpoCD          ：店舗CD
'*              : vBumonCD          ：部門CD
'*              : vZenBumonFlag     ：全部門フラグ
'*              : vShiiresakiCD     ：仕入先CD
'*              : vHaisoBumonCD     ：配送部門CD
'*              : vEigyoshoCD       ：営業所CD
'*              : vHaisoPatternCD   ：配送パターンCD
'*              : vNohinDate        ：納品日
'*              : vUpdateDateTime   ：更新日時
'*  戻り値      : 正常時：H_発注Fの更新件数
'*              : 異常時：-99
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'************************************************************************
    Dim xTmp
    Dim xPickingDate            'ﾋﾟｯｷﾝｸﾞ日
    Dim xShukkaYoteiDate        '出荷予定日
    Dim xTargetShokuzaiData()   '更新対象データ配列（食材単位）
    Dim xHatchuCnt              '[H_発注F]の更新件数
    Dim xWkCreateTime_Comment   '[WH_発注ｺﾒﾝﾄF]作成日時
    Dim xAspitID                'AspitID
    
    afExecuteTuikaHatchu = -99
    xHatchuCnt           = 0
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afExecuteTuikaHatchu")
    
    If CLng(vShiiresakiCD) <> 0 And CLng(vHaisoBumonCD) = 0 Then
        '◆仕入先への発注の場合(仕入先CD <> 0 AND 配送部門CD = 0)
        
        '==TMP_入出荷予定伝票_即受追加HF/MF/ｻﾌﾞHFの登録処理==
        
        'ｻｰﾊﾞｰ名の取得
        apstrServerName = cfGetServerName()
	    
	    '消費税率の取得
	    apintTaxRate = afGetTaxRate(vNohinDate)
	    If apintTaxRate = -99 Then
	        Exit Function
	    End If
        
        'ﾋﾟｯｷﾝｸﾞ日の取得
        If Not afGetShiiresakiPickingSettei(vShiiresakiCD, vEigyoshoCD, vTenpoCD, vHaisoPatternCD, vNohinDate, xPickingDate) Then
            Exit Function
        End If
        
        '[WH_発注入力更新2014]の対象データ取得
        xTmp = afGetTargetShokuzaiData(vCreateDateTime _
                                      ,vTenpoCD _
                                      ,vBumonCD _
                                      ,vZenBumonFlag _
                                      ,vShiiresakiCD _
                                      ,vHaisoBumonCD _
                                      ,vHaisoPatternCD _
                                      ,vNohinDate _
                                      ,xTargetShokuzaiData)
        Select Case xTmp
        Case -99    '処理エラー
            Exit Function
        Case 0      '対象データ無し
            afExecuteTuikaHatchu = 0
            Exit Function
        Case Else
        End Select
        
        '▼▼▼トランザクション開始▼▼▼
        objConn.BeginTrans
        
        'TMP_入出荷予定伝票_即受追加HF/MF/ｻﾌﾞHFの登録
        If Not afInsert_TMP_NyuShukkaYoteiF(xPickingDate, xTargetShokuzaiData, vUpdateDateTime) Then
            objConn.RollbackTrans
            Exit Function
        End If
        
        '[D_発注締め]の登録
        If Not afInsert_D_HatchuShime(vUpdateDateTime) Then
            objConn.RollbackTrans
            Exit Function
        End If
        
        '企業伝票番号の更新
        If Not afUpdateDenpyoNumber_Kigyo(vUpdateDateTime) Then
            objConn.RollbackTrans
            Exit Function
        End If
        
        '仕入先伝票番号の更新
        If Not afUpdateDenpyoNumber_Shiire(vShiiresakiCD, vUpdateDateTime) Then
            objConn.RollbackTrans
            Exit Function
        End If
        
        '==消費税計算処理==
        'AspitIDの取得
        xAspitID = apstrServerName & Session.SessionID      'ｻｰﾊﾞｰ名 + SESSIONID

        'W_消費税計算_伝票単位HF/MFの削除
        If Not afDelete_W_TaxCalculateF(vUpdateDateTime, xAspitID) Then
            objConn.RollbackTrans  
            Exit Function
        End If

        'W_消費税計算_伝票単位HF/MFの登録
        If Not afInsert_W_TaxCalculateF(vUpdateDateTime, xAspitID) Then
            objConn.RollbackTrans  
            Exit Function
        End If

        '[PW_消費税計算_伝票単位]の実行
        If Not afExecuteProcedure_Tax_Calculate(vUpdateDateTime, xAspitID) Then
            objConn.RollbackTrans  
            Exit Function
        End If

        'TMP_入出荷予定伝票_即受追加HF/MF/ｻﾌﾞHFの更新
        If Not afUpdate_TMP_NyuShukkaYoteiF(vUpdateDateTime, xAspitID) Then
            objConn.RollbackTrans  
            Exit Function
        End If

        '==S_入出荷予定伝票HF/MF/ｻﾌﾞHFの登録処理==
        If Not afInsert_S_NyuShukkaYoteiF(vUpdateDateTime) Then
            objConn.RollbackTrans  
            Exit Function
        End If
        
        '==H_発注F、H_発注ｺﾒﾝﾄFの登録処理==
        '[H_発注F]の登録
        xHatchuCnt = afInsert_H_HatchuF_Shiire(vUpdateDateTime)
        If xHatchuCnt = -99 Then
            '処理エラー
            objConn.RollbackTrans  
            Exit Function
        End If
        
        '[H_発注ｺﾒﾝﾄF]の登録
        xWkCreateTime_Comment = cfRequestToCStr("strCreateDateTime_Comment")
        If xWkCreateTime_Comment <> "" Then
            'コメントレイヤーを起動時のみ
            If Not afInsert_H_HatchuCommentF(xWkCreateTime_Comment, vUpdateDateTime) Then
                '処理エラー
                objConn.RollbackTrans  
                Exit Function
            End If
        End If
        
        objConn.CommitTrans
        '▲▲▲トランザクション終了▲▲▲
    Else
        '◆配送部門への発注の場合
        
        '==G_入荷予定Fの登録==
        
        'ﾋﾟｯｷﾝｸﾞ日の取得
        If Not afGetHaisobumonPickingSettei(vHaisoBumonCD, vTenpoCD, vHaisoPatternCD, vNohinDate, xPickingDate) Then
            Exit Function
        End If
        
        
        '出荷予定日の取得
        If Not afGetHaisobumonShukkaYoteiDate(vHaisoBumonCD, vTenpoCD, vHaisoPatternCD, vNohinDate, xShukkaYoteiDate) Then
            Exit Function
        End If
        
        '▼▼▼トランザクション開始▼▼▼
        objConn.BeginTrans
        
        '[G_入荷予定F]の登録
        xTmp = afInsert_G_NyukaYoteiF(vCreateDateTime _
                                      ,vTenpoCD _
                                      ,vBumonCD _
                                      ,vZenBumonFlag _
                                      ,vShiiresakiCD _
                                      ,vHaisoBumonCD _
                                      ,vHaisoPatternCD _
                                      ,vNohinDate _
                                      ,xShukkaYoteiDate _
                                      ,xPickingDate _
                                      ,vUpdateDateTime)
        If xTmp = -99 Then
            '処理エラー
            objConn.RollbackTrans  
            Exit Function
        End If
        
        
        '==H_発注Fの登録==
        
        '[H_発注F]の登録
        xHatchuCnt = afInsert_H_HatchuF_Haiso(vCreateDateTime _
                                             ,vTenpoCD _
                                             ,vBumonCD _
                                             ,vZenBumonFlag _
                                             ,vShiiresakiCD _
                                             ,vHaisoBumonCD _
                                             ,vHaisoPatternCD _
                                             ,vNohinDate _
                                             ,vUpdateDateTime)
        If xHatchuCnt = -99 Then
            '処理エラー
            objConn.RollbackTrans  
            Exit Function
        End If
        
        
        objConn.CommitTrans
        '▲▲▲トランザクション終了▲▲▲
    End If
    
    afExecuteTuikaHatchu = xHatchuCnt

End Function

Function afGetTaxRate(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afGetTaxRate
'*  機能概要    : 消費税率の取得
'*  引数        : ByVal vstrDate  : 新消費税開始日と比較する日付
'*  戻り値      : 正常時：消費税率
'*              : 異常時：-99
'*  備考        : 共通関数"cfGetZei"を基に作成
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xResultCode
        
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & " CASE WHEN [新消費税開始日] > ?"
    xSql = xSql & " THEN [旧消費税率]"
    xSql = xSql & " ELSE [新消費税率]"
    xSql = xSql & " END AS 消費税率"
    xSql = xSql & " FROM [M_ｺﾝﾄﾛｰﾙ] "
    xSql = xSql & " WHERE [ID] = 1 "
    Call xParameterList.AddVarchar(vstrDate, 10)            '比較用日付
    

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetTaxRate(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetTaxRate = cfTryCLng(xTemp,0)
    Case SQL_DATA_NONE
        afGetTaxRate = -99
    Case Else
        afGetTaxRate = -99
    End Select

    Set xParameterList = Nothing

End Function

Function afGetShiiresakiPickingSettei(ByVal vShiiresakiCD _
                                     ,ByVal vEigyoshoCD _
                                     ,ByVal vTenpoCD _
                                     ,ByVal vHaisoPatternCD _
                                     ,ByVal vNohinDate _
                                     ,ByRef rPickingDate)
'************************************************************************
'*  関数名      : afGetShiiresakiPickingSettei
'*  機能概要    : ﾋﾟｯｷﾝｸﾞ日の取得（仕入先）
'*  引数        : vShiiresakiCD     ：仕入先CD
'*              : vEigyoshoCD       ：営業所CD
'*              : vTenpoCD          ：店舗CD
'*              : vHaisoPatternCD   ：配送パターンCD
'*              : vNohinDate          ：納品日
'*              : rPickingDate        ：ﾋﾟｯｷﾝｸﾞ日(OUT)
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xYoubiKbn
    Dim xResultCode
    
    afGetShiiresakiPickingSettei = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afGetShiiresakiPickingSettei")
    
    '納品日の曜日区分を取得(日:1 ～ 土:7)
    xYoubiKbn = WeekDay(vNohinDate, 1)
    
    Set xParameterList = New ParameterList
    
    'ﾋﾟｯｷﾝｸﾞ日設定を取得
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " IsNull([ﾋﾟｯｷﾝｸﾞ日" & xYoubiKbn & "], -1) AS ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "FROM [M_配送基本2014_追加] WITH(NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = ? "
    xSql = xSql & "AND   [企業CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "AND   [店舗CD] IN (0, ?) "
    xSql = xSql & "AND   [営業所CD] IN (0, ?) "    
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    Call xParameterList.AddNumeric(vEigyoshoCD, 4, 0)           '営業所CD
    xSql = xSql & "ORDER BY [店舗CD] DESC, [営業所CD] DESC"
    
    'SQL実行
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetShiiresakiPickingSettei(function_TuikaHatchu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xTemp = CLng(xTemp)
        If xTemp < 0 Then
            'ﾋﾟｯｷﾝｸﾞ日設定無しの場合→ﾋﾟｯｷﾝｸﾞ日=納品日
            rPickingDate = cfFormatDateYMD(vNohinDate)
        Else
            'ﾋﾟｯｷﾝｸﾞ日= 納品日 - ﾘｰﾄﾞﾀｲﾑ
            rPickingDate = cfFormatDateYMD(DateAdd("d", xTemp * -1, vNohinDate))
        End If
        afGetShiiresakiPickingSettei = True    
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetShiiresakiPickingSettei(function_TuikaHatchu_vbs.asp):SQL_DATA_NONE(追加配送設定)", xSql, xParameterList)
    Case Else
        'SQL_NG
    End Select
    
    Set xParameterList = Nothing
    
End Function

Function afGetHaisobumonPickingSettei(ByVal vHaisoBumonCD _
                                     ,ByVal vTenpoCD _
                                     ,ByVal vHaisoPatternCD _
                                     ,ByVal vNohinDate _
                                     ,ByRef rPickingDate)
'************************************************************************
'*  関数名      : afGetHaisobumonPickingSettei
'*  機能概要    : ﾋﾟｯｷﾝｸﾞ日の取得（配送部門）
'*  引数        : vHaisoBumonCD     ：配送部門CD
'*              : vTenpoCD          ：店舗CD
'*              : vHaisoPatternCD   ：配送パターンCD
'*              : vNohinDate          ：納品日
'*              : rPickingDate        ：ﾋﾟｯｷﾝｸﾞ日(OUT)
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xResultCode
    
    afGetHaisobumonPickingSettei = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afGetHaisobumonPickingSettei")
    
    Set xParameterList = New ParameterList
    
    'ﾋﾟｯｷﾝｸﾞ日設定を取得
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & "  IsNull([ﾋﾟｯｷﾝｸﾞ日], -1) AS ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "FROM [M_配送ﾋﾟｯｷﾝｸﾞ日_追加] WITH(NOLOCK) "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND   [配送部門CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "AND   [店舗CD] IN (0, ?) "
    xSql = xSql & "AND   [地区CD] IN (0,  "
    xSql = xSql & "                   (SELECT [地区CD] "
    xSql = xSql & "                    FROM [M_店舗] "
    xSql = xSql & "                    WHERE [企業CD] = ? "
    xSql = xSql & "                    AND   [店舗CD] = ?)) "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0)         '配送部門CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC"
    
    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetHaisobumonPickingSettei(function_TuikaHatchu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xTemp = CLng(xTemp)
        'ﾋﾟｯｷﾝｸﾞ日= 納品日 - ﾘｰﾄﾞﾀｲﾑ
        rPickingDate = cfFormatDateYMD(DateAdd("d", xTemp * -1, vNohinDate))
        afGetHaisobumonPickingSettei = True   
    Case SQL_DATA_NONE
        'ﾋﾟｯｷﾝｸﾞ日設定無しの場合→ﾋﾟｯｷﾝｸﾞ日=納品日
        rPickingDate = cfFormatDateYMD(vNohinDate)
        afGetHaisobumonPickingSettei = True    
    Case Else
    End Select


    Set xParameterList = Nothing

End Function

Function afGetHaisobumonShukkaYoteiDate(ByVal vHaisoBumonCD _
                                       ,ByVal vTenpoCD _
                                       ,ByVal vHaisoPatternCD _
                                       ,ByVal vNohinDate _
                                       ,ByRef rShukkaYoteiDate)
'************************************************************************
'*  関数名      : afGetHaisobumonShukkaYoteiDate
'*  機能概要    : 出荷予定日の取得（配送部門）
'*  引数        : vHaisoBumonCD     ：配送部門CD
'*              : vTenpoCD          ：店舗CD
'*              : vHaisoPatternCD   ：配送パターンCD
'*              : vNohinDate        ：納品日
'*              : rShukkaYoteiDate  ：出荷予定日(OUT)
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xYoubiKbn
    Dim xResultCode
    
    afGetHaisobumonShukkaYoteiDate = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afGetHaisobumonShukkaYoteiDate")
    
    Set xParameterList = New ParameterList
    
    '納品日の曜日区分を取得(日:1 ～ 土:7)
    xYoubiKbn = WeekDay(vNohinDate, 1)
    
    Set xParameterList = New ParameterList
    
    '出荷予定日設定を取得
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & " IsNull([納品日" & xYoubiKbn & "], -1) AS ﾘｰﾄﾞﾀｲﾑ "
    xSql = xSql & "FROM [M_配送部門用配送基本2014_追加] WITH(NOLOCK) "
    xSql = xSql & "WHERE [企業CD] = ? "
    xSql = xSql & "AND   [配送部門CD] = ? "
    xSql = xSql & "AND   [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "AND   [店舗CD] IN (0, ?) "
    xSql = xSql & "AND   [地区CD] IN (0,  "
    xSql = xSql & "                   (SELECT [地区CD] "
    xSql = xSql & "                    FROM [M_店舗] "
    xSql = xSql & "                    WHERE [企業CD] = ? "
    xSql = xSql & "                    AND   [店舗CD] = ?)) "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vHaisoBumonCD, 4, 0)         '配送部門CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    xSql = xSql & "ORDER BY [店舗CD] DESC, [地区CD] DESC"
    
    'SQL実行
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetHaisobumonShukkaYoteiDate(function_TuikaHatchu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        xTemp = CLng(xTemp)
        If xTemp < 0 Then
            '納品日設定無しの場合→出荷予定日=納品日
            rShukkaYoteiDate = cfFormatDateYMD(vNohinDate)
        Else
            '出荷予定日= 納品日 - ﾘｰﾄﾞﾀｲﾑ
            rShukkaYoteiDate = cfFormatDateYMD(DateAdd("d", xTemp * -1, vNohinDate))
        End If
        afGetHaisobumonShukkaYoteiDate = True    
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetHaisobumonShukkaYoteiDate(function_TuikaHatchu_vbs.asp):SQL_DATA_NONE(追加配送設定)", xSql, xParameterList)
    Case Else
    End Select
    
    Set xParameterList = Nothing
    
End Function

Function afGetTargetShokuzaiData(ByVal vCreateDateTime _
                                ,ByVal vTenpoCD _
                                ,ByVal vBumonCD _
                                ,ByVal vZenBumonFlag _
                                ,ByVal vShiiresakiCD _
                                ,ByVal vHaisoBumonCD _
                                ,ByVal vHaisoPatternCD _
                                ,ByVal vNohinDate _
                                ,ByRef rTargetData())
'************************************************************************
'*  関数名      : afGetTargetShokuzaiData
'*  機能概要    : [WH_発注入力更新2014]の対象データ取得
'*  引数        : vCreateDateTime   ：作成日時
'*              : vTenpoCD          ：店舗CD
'*              : vBumonCD          ：部門CD
'*              : vZenBumonFlag     ：全部門フラグ
'*              : vShiiresakiCD     ：仕入先CD
'*              : vHaisoBumonCD     ：配送部門CD
'*              : vHaisoPatternCD   ：配送パターンCD
'*              : vNohinDate        ：納品日
'*              : rTargetData       ：対象データ格納配列
'*  戻り値      : 正常時：取得件数
'*              : 異常時：-99
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.10.4  No.17_052 食材マスタの中間テーブル構築(s-768) by 鈴木
'*              : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode

    '食材共通関数用
    Dim xObjArgument
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afGetTargetShokuzaiData")
    
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_HaisoPatternCd = True
    xObjArgument.Select_BaikaItem = True
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    '--入出荷予定伝票HF関連項目
    xSql = xSql & "      Wk_発注入力.[企業CD] "
    xSql = xSql & "    , [M_企業].[企業名称] "
    xSql = xSql & "    , Wk_発注入力.[店舗CD] "
    xSql = xSql & "    , [M_店舗].[店舗名称] "
    xSql = xSql & "    , Wk_発注入力.[部門CD] "
    xSql = xSql & "    , [M_部門].[部門名称] "
    xSql = xSql & "    , Wk_発注入力.[仕入先CD] "
    xSql = xSql & "    , [M_仕入先].[仕入先名称] "
    xSql = xSql & "    , Wk_発注入力.営業所CD AS 仕入先営業所CD "
    xSql = xSql & "    , [M_仕入先営業所].[営業所名称] "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN Wk_発注入力.[指定科目CD] = 0 "
    xSql = xSql & "        THEN Wk_発注入力.[科目CD] "
    xSql = xSql & "        ELSE Wk_発注入力.[指定科目CD] "
    xSql = xSql & "        END                              AS 科目CD "
    xSql = xSql & "    , Wk_発注入力.[発注日] "
    xSql = xSql & "    , Wk_発注入力.[納品日] AS 仕入日・精算仕入日 "
    xSql = xSql & "    , TBL_店舗使用食材.[自動検品区分] AS 検品区分 "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN ([M_仕入先].[発注区分] = 3 OR [M_仕入先].[発注区分] = 4) "
    xSql = xSql & "        THEN 1 "
    xSql = xSql & "        ELSE 0  "
    xSql = xSql & "        END                               AS 出荷確定・修正ﾌﾗｸﾞ "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN IsNull([M_仕入先営業所].[営業所CD],0) = 0 "
    xSql = xSql & "        THEN [M_仕入先].[発注FAX番号1] "
    xSql = xSql & "        ELSE [M_仕入先営業所].[発注FAX番号1]  "
    xSql = xSql & "        END                               AS 送信先FAX番号 "
    xSql = xSql & "    , [M_店舗].[FAX番号] AS 店舗FAX番号 "
    '--入出荷予定伝票MF関連項目
    xSql = xSql & "    , Wk_発注入力.[食材CD] AS 企業食材CD "
    xSql = xSql & "    , TBL_店舗使用食材.[企業食材名称] "
    xSql = xSql & "    , TBL_店舗使用食材.[規格] "
    xSql = xSql & "    , TBL_店舗使用食材.[業者食材CD] "
    xSql = xSql & "    , TBL_店舗使用食材.[発注入数] "
    xSql = xSql & "    , Wk_発注入力.[発注量] AS 発注数量 "
    xSql = xSql & "    , TBL_店舗使用食材.[発注単位] "
    xSql = xSql & "    , TBL_店舗使用食材.[発注入数] * Wk_発注入力.[発注量] AS 出荷数量・仕入数量"
    xSql = xSql & "    , TBL_店舗使用食材.[単価単位] "
    xSql = xSql & "    , TBL_店舗使用食材.[店舗売価] AS 店舗仕入単価"
    xSql = xSql & "    , Wk_発注入力.[発注量] * TBL_店舗使用食材.[店舗売価] * TBL_店舗使用食材.[発注入数] AS 店舗仕入金額"  '※端数処理はvbscriptにて行う
    xSql = xSql & "    , TBL_店舗使用食材.[本部売価] AS 仕入単価"
    xSql = xSql & "    , Wk_発注入力.[発注量] * TBL_店舗使用食材.[本部売価] * TBL_店舗使用食材.[発注入数] AS 仕入金額"      '※端数処理はvbscriptにて行う
    xSql = xSql & "    , Wk_発注入力.[摘要CD] "
    xSql = xSql & "    , Wk_発注入力.[摘要文言] "    
    xSql = xSql & "    , [M_企業仕入先].[合計端数処理区分] "    '※端数処理用
    xSql = xSql & "    , [M_企業仕入先].[合計端数桁数] "        '※端数処理用
    xSql = xSql & "    , CASE WHEN Wk_発注入力.[納品日] < TBL_店舗使用食材.[新消費税区分開始日] THEN TBL_店舗使用食材.[消費税区分] ELSE TBL_店舗使用食材.[新消費税区分] END 消費税区分"   '※消費税金額計算用
    xSql = xSql & "    , [M_企業仕入先].[消費税端数処理区分] "  '※消費税金額計算用
    xSql = xSql & "    , [M_企業仕入先].[消費税端数桁数] "      '※消費税金額計算用
    xSql = xSql & "    , TBL_店舗使用食材.[店舗単価適用ﾌﾗｸﾞ] "        
    '--入出荷予定伝票ｻﾌﾞHF関連項目
    xSql = xSql & "    , Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] "
    '--H_発注F関連項目
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN Wk_発注入力.[指定科目CD] = Wk_発注入力.[科目CD] "
    xSql = xSql & "        THEN 0 "
    xSql = xSql & "        ELSE Wk_発注入力.[指定科目CD] "
    xSql = xSql & "        END                              AS 科目CD_発注F用 "
    '--入出荷予定伝票MF関連項目
    xSql = xSql & "    , TBL_店舗使用食材.[消費税率区分] 消費税率区分 "
    xSql = xSql & "FROM WH_発注入力更新2014 AS Wk_発注入力  "
    xSql = xSql & "INNER JOIN "
    xSql = xSql & "    [M_企業仕入先] "
    xSql = xSql & "    ON [M_企業仕入先].[企業CD] = Wk_発注入力.[企業CD] "
    xSql = xSql & "    AND [M_企業仕入先].[仕入先CD] = Wk_発注入力.[仕入先CD] "
    xSql = xSql & "INNER JOIN "
    xSql = xSql & "    [M_仕入先] "
    xSql = xSql & "    ON [M_仕入先].[仕入先CD] = Wk_発注入力.[仕入先CD] "
    
    '--食材情報のJoin--
    xSql = xSql & "INNER JOIN "
    xSql = xSql &       "(" & cfGetSubQuery_TenpoShiyoShokuzai(Session("Wk_ComCd"), vTenpoCD, xObjArgument) & ") AS TBL_店舗使用食材 "
    xSql = xSql & "    ON TBL_店舗使用食材.[企業CD] = Wk_発注入力.[企業CD] "
    xSql = xSql & "    AND TBL_店舗使用食材.[企業食材CD] = Wk_発注入力.[食材CD] "
    xSql = xSql & "    AND TBL_店舗使用食材.[店舗CD] = Wk_発注入力.[店舗CD] "
    xSql = xSql & "    AND TBL_店舗使用食材.[仕入先CD] = Wk_発注入力.[仕入先CD] "
    xSql = xSql & "    AND TBL_店舗使用食材.[開始日] <= Wk_発注入力.[納品日] "
    xSql = xSql & "    AND TBL_店舗使用食材.[終了日] > Wk_発注入力.[納品日] "
    xSql = xSql & "    AND TBL_店舗使用食材.[配送ﾊﾟﾀｰﾝCD] = Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] "
    
    '--名称取得用のJoin--
    xSql = xSql & "LEFT JOIN "
    xSql = xSql & "    [M_部門] "
    xSql = xSql & "    ON [M_部門].[企業CD] = Wk_発注入力.[企業CD] "
    xSql = xSql & "    AND [M_部門].[店舗CD] = Wk_発注入力.[店舗CD] "
    xSql = xSql & "    AND [M_部門].[部門CD] = Wk_発注入力.[部門CD] "
    xSql = xSql & "LEFT JOIN "
    xSql = xSql & "    [M_企業] "
    xSql = xSql & "    ON [M_企業].[企業CD] = Wk_発注入力.[企業CD] "
    xSql = xSql & "LEFT JOIN "
    xSql = xSql & "    [M_店舗] "
    xSql = xSql & "    ON [M_店舗].[企業CD] = Wk_発注入力.[企業CD] "
    xSql = xSql & "    AND [M_店舗].[店舗CD] = Wk_発注入力.[店舗CD] "
    
    '--端数処理情報取得用のJoin--
    xSql = xSql & "LEFT JOIN "
    xSql = xSql & "    [M_仕入先営業所設定] "
    xSql = xSql & "    ON [M_仕入先営業所設定].[企業CD] = Wk_発注入力.[企業CD] "
    xSql = xSql & "    AND [M_仕入先営業所設定].[店舗CD] = Wk_発注入力.[店舗CD] "
    xSql = xSql & "    AND [M_仕入先営業所設定].[仕入先CD] = Wk_発注入力.[仕入先CD] "
    xSql = xSql & "LEFT JOIN "
    xSql = xSql & "    [M_仕入先営業所] "
    xSql = xSql & "    ON [M_仕入先営業所].[仕入先CD] = [M_仕入先営業所設定].[仕入先CD] "
    xSql = xSql & "    AND [M_仕入先営業所].[営業所CD] = [M_仕入先営業所設定].[営業所CD] "
    
    '--WHERE句--
    xSql = xSql & "WHERE "
    xSql = xSql & "    Wk_発注入力.[作成日時] = ? "
    xSql = xSql & "    AND Wk_発注入力.[AspitID] = ? "
    xSql = xSql & "    AND Wk_発注入力.[企業CD] = ? "
    xSql = xSql & "    AND Wk_発注入力.[店舗CD] = ? "
    If vZenBumonFlag = 0 Then
        xSql = xSql & "    AND Wk_発注入力.[部門CD] = ? "
    End If
    xSql = xSql & "    AND Wk_発注入力.[納品日] = ? "
    xSql = xSql & "    AND Wk_発注入力.[仕入先CD] = ? "
    xSql = xSql & "    AND Wk_発注入力.[配送部門CD] = ? "
    xSql = xSql & "    AND Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "    AND Wk_発注入力.[発注量] > 0 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    Wk_発注入力.[部門CD] "
    xSql = xSql & "    , Wk_発注入力.[科目CD] "
    xSql = xSql & "    , Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "    , Wk_発注入力.[食材CD] "

    Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    If vZenBumonFlag = 0 Then
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)          '部門CD
    End If
    Call xParameterList.AddVarchar(vNohinDate, 10)                '納品日
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    
    Call csSQLMonitorLog("function_TuikaHatchu_vbs.asp", "afGetTargetShokuzaiData", xSql, xParameterList)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rTargetData, "afGetTargetShokuzaiData(function_TuikaHatchu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetTargetShokuzaiData = xTempCnt
    Case SQL_DATA_NONE
        afGetTargetShokuzaiData = 0
    Case Else
        afGetTargetShokuzaiData = -99
    End Select
    
    Set xParameterList = Nothing
    

End Function


Function afInsert_TMP_NyuShukkaYoteiF(ByVal vPickingDate, ByVal vDataTbl(), ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : afInsert_TMP_NyuShukkaYoteiF
'*  機能概要    : TMP_入出荷予定伝票_即受追加(HF/MF/ｻﾌﾞHF)の登録
'*  引数        : vPickingDate      ：ﾋﾟｯｷﾝｸﾞ日
'*              : vDataTbl          ：対象データ格納配列
'*              : vUpdateDateTime   ：更新日時
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'************************************************************************
    '■定数宣言(HF情報格納配列Index)
    Const CON_IDX_DENPYO_NUMBER                 = 0
    Const CON_IDX_BUMON_CODE                    = 1
    Const CON_IDX_BUMON_NAME                    = 2
    Const CON_IDX_KAMOKU_CODE                   = 3
    Const CON_IDX_MEISAI_COUNT                  = 4
    Const CON_IDX_TEKIYOU_SETTEI                = 5
    
    
    
    '■変数宣言
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xTempCnt
    Dim xTemp
    Dim xHFData()                          'HF・ｻﾌﾞHF登録用データ格納配列
    Dim xResultCode
    
    Dim xintFractions_RoundKubun           '合計端数処理区分
    Dim xintFractions_Keta                 '合計端数桁数
    Dim xintTaxFractions_RoundKubun        '消費税端数処理区分
    Dim xintTaxFractions_Keta              '消費税端数桁数
    
    Dim xintTaxKubun                       '消費税区分
    
    '伝票HF共通項目
    Dim xTempKigyoCD
    Dim xTempKigyoName
    Dim xTempTenpoCD
    Dim xTempTenpoName
    Dim xTempShiiresakiCD
    Dim xTempShiiresakiName
    Dim xTempEigyoShoCD
    Dim xTempEigyoShoName
    Dim xTempHatchuDate
    Dim xTempShiireDate
    Dim xTempKenpinKubun
    Dim xTempShukkaFlg
    Dim xTempSoushinsakiFax
    Dim xTempTenpoFax
    Dim xTempHaisoPatternCD
    
    'ｷｰﾌﾞﾚｲｸ判断用
    Dim xTempBumonCD                       '部門CD 
    Dim xTempKamokuCD                      '科目CD 
    Dim xTempBumonName                     '部門名称
    
    '明細積み上げ値
    Dim xintDenpyoCnt                      '伝票数
    Dim xintMeisaiCnt                      '明細件数
    Dim xcurUchiZei_Meisai                 '内税金額_明細          ※伝票内税消費税金額取得用
    Dim xcurUchiZei_Meisai_Tenpo           '店舗内税金額_明細      ※店舗伝票内税消費税金額取得用
    Dim xintTekiyouSettei                  '摘要設定
    
    
    afInsert_TMP_NyuShukkaYoteiF = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_TMP_NyuShukkaYoteiF")
    
    Set xParameterList = New ParameterList
    
    '初期化
    xintMeisaiCnt              = 0
    xintDenpyoCnt              = 0
    xTempBumonCD               = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_BUMON_CODE, 0), 0)
    xTempKamokuCD              = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_KAMOKU_CODE, 0), 0)
    xTempBumonName             = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_BUMON_NAME, 0))
    xintTekiyouSettei          = 0
    
    '食材毎に値が変わらないデータの取得
    xintFractions_RoundKubun   = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_FRACTIONS_KUBUN, 0), P_CON_FRACTIONS_ROUND_DOWN)       '合計端数処理区分
    xintFractions_Keta         = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_FRACTIONS_KETA, 0), P_CON_FRACTIONS_KETA_1)            '合計端数桁数
    xintTaxFractions_RoundKubun= cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_TAX_FRACTIONS_KUBUN, 0), P_CON_FRACTIONS_ROUND_DOWN)   '消費税端数処理区分
    xintTaxFractions_Keta      = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_TAX_FRACTIONS_KETA, 0), P_CON_FRACTIONS_KETA_1)        '消費税端数桁数
    
    'HF共通項目の取得
    xTempKigyoCD               = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_KIGYO_CODE, 0), 0)                                     '企業CD
    xTempKigyoName             = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_KIGYO_NAME, 0))                                        '企業名称
    xTempTenpoCD               = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_TENPO_CODE, 0), 0)                                     '店舗CD
    xTempTenpoName             = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_TENPO_NAME, 0))                                        '店舗名称
    xTempShiiresakiCD          = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_SHIIRESAKI_CODE, 0), 0)                                '仕入先CD
    xTempShiiresakiName        = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_SHIIRESAKI_NAME, 0))                                   '仕入先名称
    xTempEigyoShoCD            = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_EIGYOSHO_CODE, 0), 0)                                  '営業所CD
    xTempEigyoShoName          = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_EIGYOSHO_NAME, 0))                                     '営業所名称
    xTempHatchuDate            = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_HATCHU_DATE, 0))                                       '発注日
    xTempShiireDate            = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_SHIIRE_DATE, 0))                                       '仕入日
    xTempKenpinKubun           = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_KENPIN_KUBUN, 0), 0)                                   '検品区分
    xTempShukkaFlg             = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_SHUKKA_FLG, 0), 0)                                     '出荷確定ﾌﾗｸﾞ（出荷修正ﾌﾗｸﾞ）
    xTempSoushinsakiFax        = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_SOUSHINSAKI_FAX, 0))                                   '送信先FAX番号
    xTempTenpoFax              = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_TENPO_FAX, 0))                                         '店舗FAX番号
    xTempHaisoPatternCD        = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_HAISOPATTERN_CODE, 0), 0)                              '配送ﾊﾟﾀｰﾝCD
    
    
    For xIdx = 0 To UBound(vDataTbl,2)
        
        If xintMeisaiCnt = 6 _
         Or xTempBumonCD <> cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_BUMON_CODE, xIdx), 0) _
         Or xTempKamokuCD <> cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_KAMOKU_CODE, xIdx), 0) Then
        '--*明細件数 = 6 Or [部門CD] Or [科目CD]のブレイク時
                        
            '-----------------------------------------
            'HF用配列に格納
            '-----------------------------------------
            Redim Preserve xHFData(5, xintDenpyoCnt)
            xHFData(CON_IDX_DENPYO_NUMBER, xintDenpyoCnt)                 = xintDenpyoCnt + 1
            xHFData(CON_IDX_BUMON_CODE, xintDenpyoCnt)                    = xTempBumonCD
            xHFData(CON_IDX_BUMON_NAME, xintDenpyoCnt)                    = xTempBumonName
            xHFData(CON_IDX_KAMOKU_CODE, xintDenpyoCnt)                   = xTempKamokuCD
            xHFData(CON_IDX_MEISAI_COUNT, xintDenpyoCnt)                  = xintMeisaiCnt
            xHFData(CON_IDX_TEKIYOU_SETTEI, xintDenpyoCnt)                = xintTekiyouSettei
            
            
            '-----------------------------------------
            'リセット
            '-----------------------------------------
            xintMeisaiCnt               = 0
            xTempBumonCD                = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_BUMON_CODE, xIdx), 0)
            xTempKamokuCD               = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_KAMOKU_CODE, xIdx), 0)
            xTempBumonName              = cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_BUMON_NAME, xIdx))
            xintTekiyouSettei           = 0
            
            '伝票件数のｶｳﾝﾄｱｯﾌﾟ
            xintDenpyoCnt = xintDenpyoCnt + 1
            
        End If
        
        '明細件数のｶｳﾝﾄｱｯﾌﾟ
        xintMeisaiCnt = xintMeisaiCnt +1
        
        xintTaxKubun               = cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_TAX_KUBUN, xIdx), P_CON_TAX_KUBUN_SOTOZEI)            '消費税区分

        '摘要設定
        If cfTryCLng(vDataTbl(P_CON_UPDATEDATA_IDX_TEKIYOU_CODE, xIdx), 0) <> 0 _
         Or cfTryCStr(vDataTbl(P_CON_UPDATEDATA_IDX_TEKIYOU_WORDS, xIdx)) <> "" Then
            xintTekiyouSettei = 1
        End If
        
        '--------------------------------------
        ' [TMP_入出荷予定伝票_即受追加MF]の登録
        '--------------------------------------
        xSql = ""
        xSql = xSql & "INSERT INTO [TMP_入出荷予定伝票_即受追加MF]( "
        xSql = xSql & "  [SESSIONID] "
        xSql = xSql & " ,[作成日時] "
        xSql = xSql & " ,[ｻｰﾊﾞｰ名] "
        xSql = xSql & " ,[企業CD] "
        xSql = xSql & " ,[仕入先CD] "
        xSql = xSql & " ,[企業伝票番号] "
        xSql = xSql & " ,[行番号] "
        xSql = xSql & " ,[企業食材CD] "
        xSql = xSql & " ,[企業食材名称] "
        xSql = xSql & " ,[規格] "
        xSql = xSql & " ,[業者食材CD] "
        xSql = xSql & " ,[発注入数] "
        xSql = xSql & " ,[発注数量] "
        xSql = xSql & " ,[発注単位] "
        xSql = xSql & " ,[出荷数量] "
        xSql = xSql & " ,[仕入数量] "
        xSql = xSql & " ,[単価単位] "
        xSql = xSql & " ,[店舗仕入単価] "
        xSql = xSql & " ,[店舗仕入金額] "
        xSql = xSql & " ,[仕入単価] "
        xSql = xSql & " ,[仕入金額] "
        xSql = xSql & " ,[摘要CD] "
        xSql = xSql & " ,[摘要文言] "
        'xSql = xSql & " ,[発注ID] "
        xSql = xSql & " ,[店舗単価適用ﾌﾗｸﾞ] "
        xSql = xSql & " ,[発注F用科目CD] "
        xSql = xSql & " ,[ﾕｰｻﾞID] "
        xSql = xSql & " ,[更新日付] "
        xSql = xSql & " ,[消費税区分] "
        xSql = xSql & " ,[消費税率区分] "
        xSql = xSql & ") VALUES ( "
        xSql = xSql & "  ? "    'SESSIONID
        xSql = xSql & " ,? "    '作成日時
        xSql = xSql & " ,? "    'ｻｰﾊﾞｰ名
        xSql = xSql & " ,? "    '企業CD
        xSql = xSql & " ,? "    '仕入先CD
        xSql = xSql & " ,? "    '企業伝票番号
        xSql = xSql & " ,? "    '行番号
        xSql = xSql & " ,? "    '企業食材CD
        xSql = xSql & " ,? "    '企業食材名称
        xSql = xSql & " ,? "    '規格
        xSql = xSql & " ,? "    '業者食材CD
        xSql = xSql & " ,? "    '発注入数
        xSql = xSql & " ,? "    '発注数量
        xSql = xSql & " ,? "    '発注単位
        xSql = xSql & " ,? "    '出荷数量
        xSql = xSql & " ,? "    '仕入数量
        xSql = xSql & " ,? "    '単価単位
        xSql = xSql & " ,? "    '店舗仕入単価
        xSql = xSql & " ,0 "    '店舗仕入金額  ※共通処理で計算
        xSql = xSql & " ,? "    '仕入単価
        xSql = xSql & " ,0 "    '仕入金額      ※共通処理で計算
        xSql = xSql & " ,? "    '摘要CD
        xSql = xSql & " ,? "    '摘要文言
        'xSql = xSql & " ,? "    '発注ID        '※登録しない
        xSql = xSql & " ,? "    '店舗単価適用ﾌﾗｸﾞ
        xSql = xSql & " ,? "    '発注F用科目CD
        xSql = xSql & " ,? "    'ﾕｰｻﾞID
        xSql = xSql & " ,? "    '更新日付
        xSql = xSql & " ,? "    '消費税区分
        xSql = xSql & " ,? "    '消費税率区分
        xSql = xSql & " ) "
        
        Call xParameterList.AddVarchar(Session.SessionID, 20)                                           'SESSIONID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                             '作成日時
        Call xParameterList.AddVarchar(apstrServerName, 20)                                             'ｻｰﾊﾞｰ名
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_KIGYO_CODE, xIdx), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_SHIIRESAKI_CODE, xIdx), 8, 0)      '仕入先CD
        Call xParameterList.AddNumeric(xintDenpyoCnt + 1, 9, 0)                                         '企業伝票番号
        Call xParameterList.AddNumeric(xintMeisaiCnt, 1, 0)                                             '行番号
        Call xParameterList.AddVarchar(vDataTbl(P_CON_UPDATEDATA_IDX_KIGYOSHOKUZAI_CODE, xIdx), 13)     '企業食材CD
        Call xParameterList.AddVarchar(vDataTbl(P_CON_UPDATEDATA_IDX_KIGYOSHOKUZAI_NAME, xIdx), 50)     '企業食材名称
        Call xParameterList.AddVarchar(vDataTbl(P_CON_UPDATEDATA_IDX_KIKAKU, xIdx), 50)                 '規格
        Call xParameterList.AddVarchar(vDataTbl(P_CON_UPDATEDATA_IDX_GYOSHASHOKUZAI_CODE, xIdx), 13)    '業者食材CD
        Call xParameterList.AddMoney(vDataTbl(P_CON_UPDATEDATA_IDX_HATCHU_IRISU, xIdx))                 '発注入数
        Call xParameterList.AddMoney(vDataTbl(P_CON_UPDATEDATA_IDX_HATCHU_AMOUNT, xIdx))                '発注数量
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_HATCHU_TANNI, xIdx), 4, 0)         '発注単位
        Call xParameterList.AddMoney(vDataTbl(P_CON_UPDATEDATA_IDX_SHUKKA_AMOUNT, xIdx))                '出荷数量
        Call xParameterList.AddMoney(vDataTbl(P_CON_UPDATEDATA_IDX_SHUKKA_AMOUNT, xIdx))                '仕入数量
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_TANKA_TANNI, xIdx), 4, 0)          '単価単位
        Call xParameterList.AddMoney(vDataTbl(P_CON_UPDATEDATA_IDX_TENPO_BAIKA, xIdx))                  '店舗仕入単価
        Call xParameterList.AddMoney(vDataTbl(P_CON_UPDATEDATA_IDX_HONBU_BAIKA, xIdx))                  '仕入単価
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_TEKIYOU_CODE, xIdx), 4, 0)         '摘要CD
        Call xParameterList.AddVarchar(vDataTbl(P_CON_UPDATEDATA_IDX_TEKIYOU_WORDS, xIdx), 60)          '摘要文言
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_TENPOTANKA_FLG, xIdx), 1, 0)       '店舗単価適用ﾌﾗｸﾞ
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_KAMOKU_CODE_HATCHU_F, xIdx), 4, 0) '発注F用科目CD
        Call xParameterList.AddVarchar(Session("LogonID"), 8)                                           'ﾕｰｻﾞID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                             '更新日付
        Call xParameterList.AddNumeric(xintTaxKubun, 1, 0)                                              '消費税区分
        Call xParameterList.AddNumeric(vDataTbl(P_CON_UPDATEDATA_IDX_TAX_RATE_KUBUN, xIdx), 1, 0)       '消費税率区分
    
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_TMP_NyuShukkaYoteiF:[TMP_入出荷予定伝票_即受追加MF]_" & xIdx & "(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            'DBアクセスエラー
            Set xParameterList = Nothing
            Exit Function            
        End If
        
        xParameterList.Clear()
               
    Next
    
    '◆最終伝票分のHF情報をセット
    
    '-----------------------------------------
    'HF用配列に格納
    '-----------------------------------------
    Redim Preserve xHFData(5, xintDenpyoCnt)
    xHFData(CON_IDX_DENPYO_NUMBER, xintDenpyoCnt)                 = xintDenpyoCnt + 1
    xHFData(CON_IDX_BUMON_CODE, xintDenpyoCnt)                    = xTempBumonCD
    xHFData(CON_IDX_BUMON_NAME, xintDenpyoCnt)                    = xTempBumonName
    xHFData(CON_IDX_KAMOKU_CODE, xintDenpyoCnt)                   = xTempKamokuCD
    xHFData(CON_IDX_MEISAI_COUNT, xintDenpyoCnt)                  = xintMeisaiCnt
    xHFData(CON_IDX_TEKIYOU_SETTEI, xintDenpyoCnt)                = xintTekiyouSettei
    
    
    '-----------------------------------------
    ' [TMP_入出荷予定伝票_即受追加HF]の登録
    '-----------------------------------------
    For xIdx = 0 To UBound(xHFData,2)
    
        xSql = ""
        xSql = xSql & "INSERT INTO [TMP_入出荷予定伝票_即受追加HF]( "
        xSql = xSql & "  [SESSIONID] "
        xSql = xSql & " ,[作成日時] "
        xSql = xSql & " ,[ｻｰﾊﾞｰ名] "
        xSql = xSql & " ,[企業CD] "
        xSql = xSql & " ,[企業名称] "
        xSql = xSql & " ,[企業伝票番号] "
        xSql = xSql & " ,[元企業伝票番号] "
        xSql = xSql & " ,[仕入先伝票番号] "
        xSql = xSql & " ,[店舗CD] "
        xSql = xSql & " ,[店舗名称] "
        xSql = xSql & " ,[部門CD] "
        xSql = xSql & " ,[部門名称] "
        xSql = xSql & " ,[仕入先CD] "
        xSql = xSql & " ,[仕入先名称] "
        xSql = xSql & " ,[仕入先営業所CD] "
        xSql = xSql & " ,[営業所名称] "
        xSql = xSql & " ,[科目CD] "
        xSql = xSql & " ,[発注日] "
        xSql = xSql & " ,[仕入日] "
        xSql = xSql & " ,[精算仕入日] "
        xSql = xSql & " ,[検品区分] "
        xSql = xSql & " ,[伝票区分] "
        xSql = xSql & " ,[支払区分] "
        xSql = xSql & " ,[出荷確定ﾌﾗｸﾞ] "
        xSql = xSql & " ,[出荷修正ﾌﾗｸﾞ] "
        xSql = xSql & " ,[検品ﾌﾗｸﾞ] "
        xSql = xSql & " ,[明細件数] "
        xSql = xSql & " ,[店舗伝票合計金額] "
        xSql = xSql & " ,[店舗伝票外税対象金額] "
        xSql = xSql & " ,[店舗伝票外税消費税金額] "
        xSql = xSql & " ,[伝票合計金額] "
        xSql = xSql & " ,[伝票外税対象金額] "
        xSql = xSql & " ,[伝票外税消費税金額] "
        xSql = xSql & " ,[伝票発行区分] "
        'xSql = xSql & " ,[検品日時] "
        xSql = xSql & " ,[更新ﾌﾗｸﾞ] "
        xSql = xSql & " ,[摘要設定] "
        xSql = xSql & " ,[送信先FAX番号] "
        xSql = xSql & " ,[店舗FAX番号] "
        xSql = xSql & " ,[FTP処理ﾌﾗｸﾞ] "
        xSql = xSql & " ,[ﾒｰﾙ送信ﾌﾗｸﾞ] "
        xSql = xSql & " ,[ﾕｰｻﾞID] "
        xSql = xSql & " ,[更新日付] "
        xSql = xSql & ") VALUES ( "
        xSql = xSql & "  ? "    'SESSIONID
        xSql = xSql & " ,? "    '作成日時
        xSql = xSql & " ,? "    'ｻｰﾊﾞｰ名
        xSql = xSql & " ,? "    '企業CD
        xSql = xSql & " ,? "    '企業名称
        xSql = xSql & " ,? "    '企業伝票番号
        xSql = xSql & " ,0 "    '元企業伝票番号
        xSql = xSql & " ,? "    '仕入先伝票番号
        xSql = xSql & " ,? "    '店舗CD
        xSql = xSql & " ,? "    '店舗名称
        xSql = xSql & " ,? "    '部門CD
        xSql = xSql & " ,? "    '部門名称
        xSql = xSql & " ,? "    '仕入先CD
        xSql = xSql & " ,? "    '仕入先名称
        xSql = xSql & " ,? "    '仕入先営業所CD
        xSql = xSql & " ,? "    '営業所名称
        xSql = xSql & " ,? "    '科目CD
        xSql = xSql & " ,? "    '発注日
        xSql = xSql & " ,? "    '仕入日
        xSql = xSql & " ,? "    '精算仕入日
        xSql = xSql & " ,? "    '検品区分
        xSql = xSql & " ,0 "    '伝票区分
        xSql = xSql & " ,0 "    '支払区分
        xSql = xSql & " ,? "    '出荷確定ﾌﾗｸﾞ
        xSql = xSql & " ,? "    '出荷修正ﾌﾗｸﾞ
        xSql = xSql & " ,0 "    '検品ﾌﾗｸﾞ
        xSql = xSql & " ,? "    '明細件数
        xSql = xSql & " ,0 "    '店舗伝票合計金額        ※共通処理で計算
        xSql = xSql & " ,0 "    '店舗伝票外税対象金額    ※共通処理で計算
        xSql = xSql & " ,0 "    '店舗伝票外税消費税金額  ※共通処理で計算
        xSql = xSql & " ,0 "    '伝票合計金額            ※共通処理で計算
        xSql = xSql & " ,0 "    '伝票外税対象金額        ※共通処理で計算
        xSql = xSql & " ,0 "    '伝票外税消費税金額      ※共通処理で計算
        xSql = xSql & " ,0 "    '伝票発行区分
        'xSql = xSql & " ,null " '検品日時  '※登録しない
        xSql = xSql & " ,0 "    '更新ﾌﾗｸﾞ
        xSql = xSql & " ,? "    '摘要設定
        xSql = xSql & " ,? "    '送信先FAX番号
        xSql = xSql & " ,? "    '店舗FAX番号
        xSql = xSql & " ,0 "    'FTP処理ﾌﾗｸﾞ
        xSql = xSql & " ,0 "    'ﾒｰﾙ送信ﾌﾗｸﾞ
        xSql = xSql & " ,? "    'ﾕｰｻﾞID
        xSql = xSql & " ,? "    '更新日付
        xSql = xSql & ") "
        
        Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '作成日時
        Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
        Call xParameterList.AddNumeric(xTempKigyoCD, 8, 0)                                          '企業CD
        Call xParameterList.AddVarchar(xTempKigyoName, 50)                                          '企業名称
        Call xParameterList.AddNumeric(xHFData(CON_IDX_DENPYO_NUMBER,xIdx), 8, 0)                   '企業伝票番号
        Call xParameterList.AddNumeric(xHFData(CON_IDX_DENPYO_NUMBER,xIdx), 8, 0)                   '仕入先伝票番号
        Call xParameterList.AddNumeric(xTempTenpoCD, 4, 0)                                          '店舗CD
        Call xParameterList.AddVarchar(xTempTenpoName, 50)                                          '店舗名称
        Call xParameterList.AddNumeric(xHFData(CON_IDX_BUMON_CODE, xIdx), 4, 0)                     '部門CD
        Call xParameterList.AddVarchar(xHFData(CON_IDX_BUMON_NAME, xIdx), 50)                       '部門名称
        Call xParameterList.AddNumeric(xTempShiiresakiCD, 8, 0)                                     '仕入先CD
        Call xParameterList.AddVarchar(xTempShiiresakiName, 50)                                     '仕入先名称
        Call xParameterList.AddNumeric(xTempEigyoShoCD, 3, 0)                                       '仕入先営業所CD
        Call xParameterList.AddVarchar(xTempEigyoShoName, 50)                                       '営業所名称
        Call xParameterList.AddNumeric(xHFData(CON_IDX_KAMOKU_CODE, xIdx), 4, 0)                    '科目CD
        Call xParameterList.AddVarchar(xTempHatchuDate, 10)                                         '発注日
        Call xParameterList.AddVarchar(xTempShiireDate, 10)                                         '仕入日
        Call xParameterList.AddVarchar(xTempShiireDate, 10)                                         '精算仕入日
        Call xParameterList.AddNumeric(xTempKenpinKubun, 1, 0)                                      '検品区分
        Call xParameterList.AddNumeric(xTempShukkaFlg, 1, 0)                                        '出荷確定ﾌﾗｸﾞ
        Call xParameterList.AddNumeric(xTempShukkaFlg, 1, 0)                                        '出荷修正ﾌﾗｸﾞ
        Call xParameterList.AddNumeric(xHFData(CON_IDX_MEISAI_COUNT, xIdx), 1, 0)                   '明細件数
        Call xParameterList.AddNumeric(xHFData(CON_IDX_TEKIYOU_SETTEI, xIdx), 1, 0)                 '摘要設定
        Call xParameterList.AddVarchar(xTempSoushinsakiFax, 13)                                     '送信先FAX番号
        Call xParameterList.AddVarchar(xTempTenpoFax, 13)                                           '店舗FAX番号
        Call xParameterList.AddVarchar(Session("LogonID"), 8)                                       'ﾕｰｻﾞID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
        
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_TMP_NyuShukkaYoteiF:[TMP_入出荷予定伝票_即受追加HF]_" & xIdx & "(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            'DBアクセスエラー
            Set xParameterList = Nothing
            Exit Function        
        End If
        
        xParameterList.Clear()
    
    Next
    
   '-----------------------------------------
   ' [TMP_入出荷予定伝票_即受追加ｻﾌﾞHF]の登録
   '-----------------------------------------    

    For xIdx = 0 To Ubound(xHFData,2)    
        xSql = ""
        xSql = xSql & "INSERT INTO [TMP_入出荷予定伝票_即受追加ｻﾌﾞHF]( "
        xSql = xSql & "  [SESSIONID] "
        xSql = xSql & " ,[作成日時] "
        xSql = xSql & " ,[ｻｰﾊﾞｰ名] "
        xSql = xSql & " ,[企業CD] "
        xSql = xSql & " ,[仕入先CD] "
        xSql = xSql & " ,[企業伝票番号] "
        xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & " ,[消費税率] "
        xSql = xSql & " ,[ﾋﾟｯｷﾝｸﾞ日] "
        xSql = xSql & " ,[伝票内税消費税金額] "
        xSql = xSql & " ,[店舗伝票内税消費税金額] "
        xSql = xSql & " ,[ﾕｰｻﾞID] "
        xSql = xSql & " ,[更新日付] "
        xSql = xSql & ") VALUES ( "
        xSql = xSql & "  ? "    'SESSIONID
        xSql = xSql & " ,? "    '作成日時
        xSql = xSql & " ,? "    'ｻｰﾊﾞｰ名
        xSql = xSql & " ,? "    '企業CD
        xSql = xSql & " ,? "    '仕入先CD
        xSql = xSql & " ,? "    '企業伝票番号
        xSql = xSql & " ,? "    '配送ﾊﾟﾀｰﾝCD
        xSql = xSql & " ,? "    '消費税率
        xSql = xSql & " ,? "    'ﾋﾟｯｷﾝｸﾞ日
        xSql = xSql & " ,0 "    '伝票内税消費税金額      ※共通処理で計算
        xSql = xSql & " ,0 "    '店舗伝票内税消費税金額  ※共通処理で計算
        xSql = xSql & " ,? "    'ﾕｰｻﾞID
        xSql = xSql & " ,? "    '更新日付
        xSql = xSql & ") "
        
        Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '作成日時
        Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
        Call xParameterList.AddNumeric(xTempKigyoCD, 8, 0)                                          '企業CD
        Call xParameterList.AddNumeric(xTempShiiresakiCD, 8, 0)                                     '仕入先CD
        Call xParameterList.AddNumeric(xHFData(CON_IDX_DENPYO_NUMBER, xIdx), 8, 0)                  '企業伝票番号
        Call xParameterList.AddNumeric(xTempHaisoPatternCD, 4, 0)                                   '配送ﾊﾟﾀｰﾝCD
        Call xParameterList.AddMoney(apintTaxRate)                                                  '消費税率
        Call xParameterList.AddVarchar(vPickingDate, 10)                                            'ﾋﾟｯｷﾝｸﾞ日
        Call xParameterList.AddVarchar(Session("LogonID"), 8)                                       'ﾕｰｻﾞID
        Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
        
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_TMP_NyuShukkaYoteiF:[TMP_入出荷予定伝票_即受追加ｻﾌﾞHF]_" & xIdx & "(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            'DBアクセスエラー
            Set xParameterList = Nothing
            Exit Function        
        End If
        
        xParameterList.Clear()
    
    Next
    
    
    afInsert_TMP_NyuShukkaYoteiF = True

End Function

Function afInsert_D_HatchuShime(ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : Function afInsert_D_HatchuShime
'*  機能概要    : [D_発注締め]登録処理
'*  引数        : vUpdateDateTime : 更新日付
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afInsert_D_HatchuShime = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_D_HatchuShime")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " INSERT INTO [D_発注締め] ("
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[発注締年月日] "
    xSql = xSql & " ,[発注締時間] "
    xSql = xSql & " ,[発注行数] "
    xSql = xSql & " ,[伝票枚数] "
    xSql = xSql & " ,[追加配送区分] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,LEFT([更新日付],10) AS  発注締年月日"
    xSql = xSql & " ,RIGHT([更新日付],8) AS 発注締時間"
    xSql = xSql & " ,SUM([明細件数]) AS 発注行数"
    xSql = xSql & " ,COUNT(*) AS 伝票枚数"
    xSql = xSql & " ,1 AS 追加配送区分" '即受追加配送
    xSql = xSql & " ,[更新日付]"
    xSql = xSql & " FROM [TMP_入出荷予定伝票_即受追加HF] "
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ? "
    xSql = xSql & " GROUP BY "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[更新日付] "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
    Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_D_HatchuShime(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function        
    End If
    
    Set xParameterList = Nothing
    
    afInsert_D_HatchuShime = True

End Function

Function afUpdateDenpyoNumber_Kigyo(ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : Function afUpdateDenpyoNumber_Kigyo
'*  機能概要    : [TMP_入出荷予定伝票_即受追加HF/MF/ｻﾌﾞHF]の[企業伝票番号]、
'*              : [M_企業].[仕入最終伝票番号]を更新
'*  引数        : vUpdateDateTime : 更新日付
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : TMP_入出荷予定伝票_即受追加〇〇の実際の更新は
'*              : afUpdateTMPDenpyoNumberSQLで行う
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xDummy
    Dim xintDenpyoCnt
    Dim xResultCode
    
    afUpdateDenpyoNumber_Kigyo = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afUpdateDenpyoNumber_Kigyo")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  [仕入開始伝票番号]"
    xSql = xSql & " ,[仕入終了伝票番号]"
    xSql = xSql & " ,[仕入最終伝票番号]"
    xSql = xSql & " FROM [M_企業] WITH(UPDLOCK, ROWLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afUpdateDenpyoNumber_Kigyo(function_TuikaHatchu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear()
    
    '[TMP_入出荷予定伝票_即受追加MF]の更新
    If Not afUpdateTMPDenpyoNumberSQL(P_CON_TBL_KUBUN_MF, "Kigyo", vUpdateDateTime, xTempTbl(0,0), xTempTbl(1,0), xTempTbl(2,0), xDummy) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '[TMP_入出荷予定伝票_即受追加HF]の更新
    If Not afUpdateTMPDenpyoNumberSQL(P_CON_TBL_KUBUN_HF, "Kigyo", vUpdateDateTime, xTempTbl(0,0), xTempTbl(1,0), xTempTbl(2,0), xintDenpyoCnt) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '[TMP_入出荷予定伝票_即受追加ｻﾌﾞHF]の更新
    If Not afUpdateTMPDenpyoNumberSQL(P_CON_TBL_KUBUN_SUB_HF, "Kigyo", vUpdateDateTime, xTempTbl(0,0), xTempTbl(1,0), xTempTbl(2,0), xDummy) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '[M_企業].[仕入最終伝票番号]の更新
    xSql = ""
    xSql = xSql & " UPDATE [M_企業] SET "
    xSql = xSql & " [仕入最終伝票番号] = CASE WHEN [仕入最終伝票番号] + ? > [仕入終了伝票番号]"
    xSql = xSql & "                           THEN [仕入最終伝票番号] + ? - [仕入終了伝票番号] + [仕入開始伝票番号] - 1"
    xSql = xSql & "                           ELSE [仕入最終伝票番号] + ? END"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(xintDenpyoCnt, 8, 0)         '登録伝票件数
    Call xParameterList.AddNumeric(xintDenpyoCnt, 8, 0)         '登録伝票件数
    Call xParameterList.AddNumeric(xintDenpyoCnt, 8, 0)         '登録伝票件数
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateDenpyoNumber_Kigyo(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afUpdateDenpyoNumber_Kigyo = True

End Function

Function afUpdateDenpyoNumber_Shiire(ByVal vShiiresakiCD, ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : Function afUpdateDenpyoNumber_Shiire
'*  機能概要    : [TMP_入出荷予定伝票_即受追加HF]の[仕入先伝票番号]、
'*              : [M_仕入先].[自社最終伝票番号]を更新
'*  引数        : vShiiresakiCD     : 仕入先CD
'*              : vUpdateDateTime   : 更新日付
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : TMP_入出荷予定伝票_即受追加HFの実際の更新は
'*              : afUpdateTMPDenpyoNumberSQLで行う
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    Dim xintDenpyoCnt
    Dim xResultCode
    afUpdateDenpyoNumber_Shiire = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afUpdateDenpyoNumber_Shiire")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  [自社開始伝票番号]"
    xSql = xSql & " ,[自社終了伝票番号]"
    xSql = xSql & " ,[自社最終伝票番号]"
    xSql = xSql & " FROM [M_仕入先] WITH(UPDLOCK, ROWLOCK)"
    xSql = xSql & " WHERE [仕入先CD] = ?"
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)   '仕入先CD

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afUpdateDenpyoNumber_Shiire(function_TuikaHatchu_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        Set xParameterList = Nothing
        Exit Function
    End Select

    xParameterList.Clear()
    
    '[TMP_入出荷予定伝票_即受追加HF]の更新
    If Not afUpdateTMPDenpyoNumberSQL(P_CON_TBL_KUBUN_HF, "Shiire", vUpdateDateTime, xTempTbl(0,0), xTempTbl(1,0), xTempTbl(2,0), xintDenpyoCnt) Then
        Set xParameterList = Nothing
        Exit Function
    End If
    
    
    '[M_仕入先].[自社最終伝票番号]の更新
    xSql = ""
    xSql = xSql & " UPDATE [M_仕入先] SET "
    xSql = xSql & " [自社最終伝票番号] = CASE WHEN [自社最終伝票番号] + ? > [自社終了伝票番号]"
    xSql = xSql & "                           THEN [自社最終伝票番号] + ? - [自社終了伝票番号] + [自社開始伝票番号] - 1"
    xSql = xSql & "                           ELSE [自社最終伝票番号] + ? END"
    xSql = xSql & " WHERE [仕入先CD] = ?"
    Call xParameterList.AddNumeric(xintDenpyoCnt, 8, 0)         '登録伝票件数
    Call xParameterList.AddNumeric(xintDenpyoCnt, 8, 0)         '登録伝票件数
    Call xParameterList.AddNumeric(xintDenpyoCnt, 8, 0)         '登録伝票件数
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateDenpyoNumber_Shiire(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afUpdateDenpyoNumber_Shiire = True

End Function



Function afUpdateTMPDenpyoNumberSQL(ByVal vintTblKubun _
                                   ,ByVal vstrColumn _
                                   ,ByVal vUpdateDateTime _
                                   ,ByVal vlngDenpyoNumber_Start _
                                   ,ByVal vlngDenpyoNumber_End _
                                   ,ByVal vlngDenpyoNumber_Last _
                                   ,ByRef rDenpyoCnt)
'************************************************************************
'*  関数名      : Function afUpdateTMPDenpyoNumberSQL
'*  機能概要    : [TMP_入出荷予定伝票_即受追加HF/MF/ｻﾌﾞHF]の伝票番号を更新
'*  引数        : vintTblKubun              : テーブル区分（1:HF 2:MF 3:ｻﾌﾞHF）
'*              : vstrColumn                : 更新対象項目（Kigyo:[企業伝票番号] Shiire:[仕入先伝票番号]）
'*              : vUpdateDateTime           : 更新日時
'*              : vlngDenpyoNumber_Start    : 開始伝票番号
'*              : vlngDenpyoNumber_End      : 終了伝票番号
'*              : vlngDenpyoNumber_Last     : 最終伝票番号
'*              : rDenpyoCnt                : 更新件数
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : TMP.伝票番号 + [最終伝票番号] > [終了伝票番号] の場合は [開始伝票番号]に戻って振りなおす
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afUpdateTMPDenpyoNumberSQL = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afUpdateTMPDenpyoNumberSQL")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " UPDATE"
    Select Case vintTblKubun
    Case P_CON_TBL_KUBUN_HF
        xSql = xSql & " [TMP_入出荷予定伝票_即受追加HF]"
    Case P_CON_TBL_KUBUN_MF
        xSql = xSql & " [TMP_入出荷予定伝票_即受追加MF]"
    Case P_CON_TBL_KUBUN_SUB_HF
        xSql = xSql & " [TMP_入出荷予定伝票_即受追加ｻﾌﾞHF]"
    End Select
    xSql = xSql & " SET "
    If vstrColumn = "Kigyo" Then
        xSql = xSql & " [企業伝票番号] = CASE WHEN [企業伝票番号] + ? > ?"
        xSql = xSql & "                       THEN [企業伝票番号] + ? - ? + ? - 1"
        xSql = xSql & "                       ELSE [企業伝票番号] + ? END"
    Else
        xSql = xSql & " [仕入先伝票番号] = CASE WHEN [仕入先伝票番号] + ? > ?"
        xSql = xSql & "                         THEN [仕入先伝票番号] + ? - ? + ? - 1"
        xSql = xSql & "                         ELSE [仕入先伝票番号] + ? END"
    End If
    Call xParameterList.AddNumeric(vlngDenpyoNumber_Last, 8, 0)     '最終伝票番号
    Call xParameterList.AddNumeric(vlngDenpyoNumber_End, 8, 0)      '終了伝票番号
    Call xParameterList.AddNumeric(vlngDenpyoNumber_Last, 8, 0)     '最終伝票番号
    Call xParameterList.AddNumeric(vlngDenpyoNumber_End, 8, 0)      '終了伝票番号
    Call xParameterList.AddNumeric(vlngDenpyoNumber_Start, 8, 0)    '開始伝票番号
    Call xParameterList.AddNumeric(vlngDenpyoNumber_Last, 8, 0)     '最終伝票番号
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
    Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateTMPDenpyoNumberSQL_" & vintTblKubun & "(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    
    rDenpyoCnt = cfTryCLng(xTempCnt,0)
    
    afUpdateTMPDenpyoNumberSQL = True
    
End Function

Function afDelete_W_TaxCalculateF(ByVal vUpdateDateTime, ByVal vAspitID)
'************************************************************************
'*  関数名　　: afDelete_W_TaxCalculateF() 
'*  機能概要　: W_消費税計算_伝票単位HF/MFの削除
'*  引数　　　: vUpdateDateTime：更新日時
'*      　　　: vAspitID       ：AspitID
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 無し
'*  更新履歴  : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afDelete_W_TaxCalculateF = False
    
    Set xParameterList = New ParameterList
    
    '--------------------------------------
    ' [W_消費税計算_伝票単位MF]の削除
    '--------------------------------------
    xSql = ""
    xSql = xSql & " DELETE FROM W_消費税計算_伝票単位MF"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(vAspitID, 60)            'AspitID
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDelete_W_TaxCalculateF:[W_消費税計算_伝票単位MF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function            
    End If
    
    xParameterList.Clear()

    '--------------------------------------
    ' [W_消費税計算_伝票単位HF]の削除
    '--------------------------------------
    xSql = ""
    xSql = xSql & " DELETE FROM W_消費税計算_伝票単位HF"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(vAspitID, 60)            'AspitID
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDelete_W_TaxCalculateF:[W_消費税計算_伝票単位HF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function            
    End If

    xParameterList.Clear()

    afDelete_W_TaxCalculateF = True

End Function

Function afInsert_W_TaxCalculateF(ByVal vUpdateDateTime, ByVal vAspitID)
'************************************************************************
'*  関数名      : afInsert_W_TaxCalculateF
'*  機能概要    : W_消費税計算_伝票単位HF/MFの登録
'*  引数　　　  : vUpdateDateTime：更新日時
'*      　　　  : vAspitID       ：AspitID
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode

    afInsert_W_TaxCalculateF = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_W_TaxCalculateF")
    
    Set xParameterList = New ParameterList
    
    '--------------------------------------
    ' [W_消費税計算_伝票単位MF]の登録
    '--------------------------------------
    xSql = ""
    xSql = xSql & " INSERT INTO W_消費税計算_伝票単位MF ("
    xSql = xSql & " 作成日時"
    xSql = xSql & " , AspitID"
    xSql = xSql & " , IN_伝票種類区分"
    xSql = xSql & " , IN_企業CD"
    xSql = xSql & " , IN_企業伝票番号"
    xSql = xSql & " , IN_行番号"
    xSql = xSql & " , IN_企業食材CD"
    xSql = xSql & " , IN_業者食材CD"
    xSql = xSql & " , IN_仕入数量"
    xSql = xSql & " , IN_店舗単価"
    xSql = xSql & " , IN_単価"
    xSql = xSql & " , IN_消費税区分"
    xSql = xSql & " , IN_消費税率区分"
    xSql = xSql & " )"
    xSql = xSql & " SELECT"
    xSql = xSql & " 作成日時"
    xSql = xSql & " , ? AspitID"
    xSql = xSql & " , 1 IN_伝票種類区分"
    xSql = xSql & " , 企業CD"						
    xSql = xSql & " , 企業伝票番号"						
    xSql = xSql & " , 行番号"						
    xSql = xSql & " , 企業食材CD"						
    xSql = xSql & " , 業者食材CD"						
    xSql = xSql & " , 仕入数量"						
    xSql = xSql & " , 店舗仕入単価"						
    xSql = xSql & " , 仕入単価"						
    xSql = xSql & " , 消費税区分"						
    xSql = xSql & " , 消費税率区分"						
    xSql = xSql & " FROM TMP_入出荷予定伝票_即受追加MF WITH(NOLOCK)"
    xSql = xSql & " WHERE TMP_入出荷予定伝票_即受追加MF.SESSIONID = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加MF.作成日時 = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加MF.ｻｰﾊﾞｰ名 = ?"

    Call xParameterList.AddVarchar(vAspitID, 60)                'AspitID
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_W_TaxCalculateF:[W_消費税計算_伝票単位MF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function            
    End If

    xParameterList.Clear()
        
   '-----------------------------------------
   ' [W_消費税計算_伝票単位HF]の登録
   '-----------------------------------------
    xSql = ""
    xSql = xSql & " INSERT INTO W_消費税計算_伝票単位HF ("
    xSql = xSql & " 作成日時"
    xSql = xSql & " , AspitID"
    xSql = xSql & " , IN_伝票種類区分"
    xSql = xSql & " , IN_企業CD"
    xSql = xSql & " , IN_企業伝票番号"
    xSql = xSql & " , IN_店舗CD"
    xSql = xSql & " , IN_仕入先CD"
    xSql = xSql & " , IN_仕入先営業所CD"
    xSql = xSql & " , IN_基準日"
    xSql = xSql & " , IN_伝票区分"
    xSql = xSql & " , IN_返品元年月"
    xSql = xSql & " , IN_旧税率フラグ"
    xSql = xSql & " , IN_M企業仕入先_締日"
    xSql = xSql & " , IN_M企業仕入先_消費税端数処理区分"
    xSql = xSql & " , IN_M企業仕入先_合計端数桁数"
    xSql = xSql & " , IN_M企業仕入先_合計端数処理区分"
    xSql = xSql & " , IN_M企業仕入先_消費税計算方法切替月度"
    xSql = xSql & " , IN_M企業仕入先_消費税計算方法区分"
    xSql = xSql & " , IN_M企業仕入先_消費税端数桁数"
    xSql = xSql & " )"
    xSql = xSql & " SELECT"
    xSql = xSql & " 作成日時"
    xSql = xSql & " , ? AspitID"
    xSql = xSql & " , 1 IN_伝票種類区分"
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.企業CD"					
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.企業伝票番号"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.店舗CD"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.仕入先CD"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.仕入先営業所CD"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.発注日"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票区分"						
    xSql = xSql & " , '' IN_返品元年月"
    xSql = xSql & " , 0 IN_旧税率フラグ"
    xSql = xSql & " , M_企業仕入先.締日"						
    xSql = xSql & " , M_企業仕入先.消費税端数処理区分"						
    xSql = xSql & " , M_企業仕入先.合計端数桁数"						
    xSql = xSql & " , M_企業仕入先.合計端数処理区分"						
    xSql = xSql & " , M_企業仕入先.消費税計算方法切替月度"						
    xSql = xSql & " , M_企業仕入先.消費税計算方法区分"
    xSql = xSql & " , M_企業仕入先.消費税端数桁数"
    xSql = xSql & " FROM TMP_入出荷予定伝票_即受追加HF WITH(NOLOCK)"
    xSql = xSql & "   LEFT JOIN M_企業仕入先 WITH(NOLOCK)"
    xSql = xSql & "   ON M_企業仕入先.企業CD = TMP_入出荷予定伝票_即受追加HF.企業CD"
    xSql = xSql & "   AND M_企業仕入先.仕入先CD = TMP_入出荷予定伝票_即受追加HF.仕入先CD"
    xSql = xSql & " WHERE TMP_入出荷予定伝票_即受追加HF.SESSIONID = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加HF.作成日時 = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加HF.ｻｰﾊﾞｰ名 = ?"

    Call xParameterList.AddVarchar(vAspitID, 60)                'AspitID
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名
        
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_W_TaxCalculateF:[W_消費税計算_伝票単位HF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function        
    End If
        
    xParameterList.Clear()

    afInsert_W_TaxCalculateF = True

End Function

Function afExecuteProcedure_Tax_Calculate(ByVal vUpdateDateTime, ByVal vAspitID)
'************************************************************************
'*  関数名      : Function afExecuteProcedure_Tax_Calculate
'*  機能概要    : ストアドプロシージャ「PW_消費税計算_伝票単位」の実行
'*  引数　　　  : vUpdateDateTime：更新日時
'*      　　　  : vAspitID       ：AspitID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'************************************************************************
Dim xCommand
Dim xErrorCd
	
	afExecuteProcedure_Tax_Calculate = False
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PW_消費税計算_伝票単位"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value", 3, 4)									    '実行結果
        .Parameters.Append .CreateParameter("varCreateDateTime", 200, 1, 26, vUpdateDateTime)	    '作成日時
        .Parameters.Append .CreateParameter("varAspitId", 200, 1, 60, vAspitID)	                    'AspitID
		Call csOutputLogTxt(0, "afExecuteProcedure_Tax_Calculate(function_TuikaHatchu_vbs.asp):【PW_消費税計算_伝票単位】varCreateDateTime=" & vUpdateDateTime & ",varAspitId=" & vAspitID, "Debug", SESSION("PROCID"))
		
		'実行
		.Execute
		
		'ｴﾗｰｺｰﾄﾞｾｯﾄ
		If .Parameters("R_Value").Value = "" Then
			xErrorCd = 99
		Else
			xErrorCd = .Parameters("R_Value").Value
		End If
		If xErrorCd <> 0 Then
			aplngResultCode = G_CON_RESULT_CODE_NG
			Call csOutputLogTxt(Err.Number, "afExecuteProcedure_Tax_Calculate(function_TuikaHatchu_vbs.asp):" & xErrorCd & ":" & Err.Description, "Error", SESSION("PROCID"))
			Set xCommand = Nothing
			Exit Function
		End If
		
	End With
	
	Set xCommand = Nothing
	
	afExecuteProcedure_Tax_Calculate = True
	
End Function

Function afUpdate_TMP_NyuShukkaYoteiF(ByVal vUpdateDateTime, ByVal vAspitID)
'************************************************************************
'*  関数名      : afUpdate_TMP_NyuShukkaYoteiF
'*  機能概要    : TMP_入出荷予定伝票_即受追加(HF/MF/ｻﾌﾞHF)の更新
'*  引数        : vUpdateDateTime：更新日時
'*      　　　  : vAspitID       ：AspitID
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode

    afUpdate_TMP_NyuShukkaYoteiF = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afUpdate_TMP_NyuShukkaYoteiF")
    
    Set xParameterList = New ParameterList
    
    '--------------------------------------
    ' [TMP_入出荷予定伝票_即受追加MF]の更新
    '--------------------------------------
    xSql = ""
    xSql = xSql & " UPDATE TMP_入出荷予定伝票_即受追加MF SET"
    xSql = xSql & " TMP_入出荷予定伝票_即受追加MF.店舗仕入金額     = W_消費税計算_伝票単位MF.OUT_店舗仕入金額"				
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加MF.仕入金額       = W_消費税計算_伝票単位MF.OUT_仕入金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加MF.税抜単価       = W_消費税計算_伝票単位MF.OUT_税抜単価"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加MF.店舗税抜単価   = W_消費税計算_伝票単位MF.OUT_店舗税抜単価"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加MF.単価消費税     = W_消費税計算_伝票単位MF.OUT_単価消費税"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加MF.店舗単価消費税 = W_消費税計算_伝票単位MF.OUT_店舗単価消費税"						
    xSql = xSql & " FROM TMP_入出荷予定伝票_即受追加MF"
    xSql = xSql & "   INNER JOIN ("
    xSql = xSql & "     SELECT"
    xSql = xSql & "     作成日時"
    xSql = xSql & "     , AspitID"
    xSql = xSql & " 	, IN_企業CD"
    xSql = xSql & " 	, IN_企業伝票番号"
    xSql = xSql & " 	, IN_行番号"
    xSql = xSql & " 	, IN_伝票種類区分"
    xSql = xSql & "     , OUT_店舗仕入金額"
    xSql = xSql & "     , OUT_仕入金額"
    xSql = xSql & "     , OUT_税抜単価"
    xSql = xSql & "     , OUT_店舗税抜単価"
    xSql = xSql & "     , OUT_単価消費税"
    xSql = xSql & "     , OUT_店舗単価消費税"
    xSql = xSql & "     FROM W_消費税計算_伝票単位MF WITH(NOLOCK)"
    xSql = xSql & "   ) W_消費税計算_伝票単位MF"
    xSql = xSql & "   ON W_消費税計算_伝票単位MF.AspitID = ?"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加MF.作成日時 = W_消費税計算_伝票単位MF.作成日時"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加MF.企業CD = W_消費税計算_伝票単位MF.IN_企業CD"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加MF.企業伝票番号 = W_消費税計算_伝票単位MF.IN_企業伝票番号"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加MF.行番号 = W_消費税計算_伝票単位MF.IN_行番号"
    xSql = xSql & "   AND W_消費税計算_伝票単位MF.IN_伝票種類区分 = 1"
    xSql = xSql & " WHERE TMP_入出荷予定伝票_即受追加MF.SESSIONID = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加MF.作成日時 = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加MF.ｻｰﾊﾞｰ名 = ?"

    Call xParameterList.AddVarchar(vAspitID, 60)                'AspitID
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdate_TMP_NyuShukkaYoteiF:[TMP_入出荷予定伝票_即受追加MF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function            
    End If

    xParameterList.Clear()
        
    '-----------------------------------------
    ' [TMP_入出荷予定伝票_即受追加HF]の更新
    '-----------------------------------------
    xSql = ""
    xSql = xSql & " UPDATE TMP_入出荷予定伝票_即受追加HF SET"	
    xSql = xSql & " TMP_入出荷予定伝票_即受追加HF.店舗伝票合計金額                      = W_消費税計算_伝票単位HF.OUT_店舗伝票合計金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.店舗伝票外税対象金額                = W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額"					
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.店舗伝票外税消費税金額              = W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票合計金額                        = W_消費税計算_伝票単位HF.OUT_伝票合計金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票外税対象金額                    = W_消費税計算_伝票単位HF.OUT_伝票外税対象金額"					
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票外税消費税金額                  = W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.返品元年月                          = W_消費税計算_伝票単位HF.IN_返品元年月"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.旧税率ﾌﾗｸﾞ                          = W_消費税計算_伝票単位HF.OUT_旧税率フラグ"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.店舗伝票外税対象金額_標準税率対象   = W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.店舗伝票外税対象金額_軽減税率対象   = W_消費税計算_伝票単位HF.OUT_店舗伝票外税対象金額_軽減税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.店舗伝票外税消費税金額_標準税率対象 = W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.店舗伝票外税消費税金額_軽減税率対象 = W_消費税計算_伝票単位HF.OUT_店舗伝票外税消費税金額_軽減税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票外税対象金額_標準税率対象       = W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票外税対象金額_軽減税率対象       = W_消費税計算_伝票単位HF.OUT_伝票外税対象金額_軽減税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票外税消費税金額_標準税率対象     = W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加HF.伝票外税消費税金額_軽減税率対象     = W_消費税計算_伝票単位HF.OUT_伝票外税消費税金額_軽減税率対象"
    xSql = xSql & " FROM TMP_入出荷予定伝票_即受追加HF"
    xSql = xSql & "   INNER JOIN ("
    xSql = xSql & "     SELECT"
    xSql = xSql & "     作成日時"
    xSql = xSql & "     , AspitID"
    xSql = xSql & " 	, IN_企業CD"
    xSql = xSql & " 	, IN_企業伝票番号"
    xSql = xSql & " 	, IN_伝票種類区分"
    xSql = xSql & "     , IN_仕入先CD"
    xSql = xSql & "     , IN_基準日"
    xSql = xSql & "     , OUT_店舗伝票合計金額"						
    xSql = xSql & "     , OUT_店舗伝票外税対象金額"						
    xSql = xSql & "     , OUT_店舗伝票外税消費税金額"						
    xSql = xSql & "     , OUT_伝票合計金額"						
    xSql = xSql & "     , OUT_伝票外税対象金額"						
    xSql = xSql & "     , OUT_伝票外税消費税金額"						
    xSql = xSql & "     , IN_返品元年月"						
    xSql = xSql & "     , OUT_旧税率フラグ"						
    xSql = xSql & "     , OUT_店舗伝票外税対象金額_標準税率対象"						
    xSql = xSql & "     , OUT_店舗伝票外税対象金額_軽減税率対象"						
    xSql = xSql & "     , OUT_店舗伝票外税消費税金額_標準税率対象"						
    xSql = xSql & "     , OUT_店舗伝票外税消費税金額_軽減税率対象"						
    xSql = xSql & "     , OUT_伝票外税対象金額_標準税率対象"						
    xSql = xSql & "     , OUT_伝票外税対象金額_軽減税率対象"						
    xSql = xSql & "     , OUT_伝票外税消費税金額_標準税率対象"						
    xSql = xSql & "     , OUT_伝票外税消費税金額_軽減税率対象"						
    xSql = xSql & "     FROM W_消費税計算_伝票単位HF WITH(NOLOCK)"
    xSql = xSql & "   ) W_消費税計算_伝票単位HF"
    xSql = xSql & "   ON W_消費税計算_伝票単位HF.AspitID = ?"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加HF.作成日時 = W_消費税計算_伝票単位HF.作成日時"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加HF.企業CD = W_消費税計算_伝票単位HF.IN_企業CD"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加HF.企業伝票番号 = W_消費税計算_伝票単位HF.IN_企業伝票番号"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加HF.仕入先CD = W_消費税計算_伝票単位HF.IN_仕入先CD"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加HF.発注日 = W_消費税計算_伝票単位HF.IN_基準日"
    xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_伝票種類区分 = 1"
    xSql = xSql & " WHERE TMP_入出荷予定伝票_即受追加HF.SESSIONID = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加HF.作成日時 = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加HF.ｻｰﾊﾞｰ名 = ?"
        
    Call xParameterList.AddVarchar(vAspitID, 60)                'AspitID
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名
        
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdate_TMP_NyuShukkaYoteiF:[TMP_入出荷予定伝票_即受追加HF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function        
    End If
        
    xParameterList.Clear()

   '-----------------------------------------
   ' [TMP_入出荷予定伝票_即受追加ｻﾌﾞHF]の更新
   '-----------------------------------------
    xSql = ""
    xSql = xSql & " UPDATE TMP_入出荷予定伝票_即受追加ｻﾌﾞHF SET"	
    xSql = xSql & " TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.消費税率                              = W_消費税計算_伝票単位HF.OUT_消費税率"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.伝票内税消費税金額                  = W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.店舗伝票内税消費税金額              = W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.消費税率_軽減                       = W_消費税計算_伝票単位HF.OUT_消費税率_軽減"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.店舗伝票内税対象金額                = W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.店舗伝票内税対象金額_標準税率対象   = W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.店舗伝票内税対象金額_軽減税率対象   = W_消費税計算_伝票単位HF.OUT_店舗伝票内税対象金額_軽減税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.店舗伝票内税消費税金額_標準税率対象 = W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.店舗伝票内税消費税金額_軽減税率対象 = W_消費税計算_伝票単位HF.OUT_店舗伝票内税消費税金額_軽減税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.伝票内税対象金額                    = W_消費税計算_伝票単位HF.OUT_伝票内税対象金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.伝票内税対象金額_標準税率対象       = W_消費税計算_伝票単位HF.OUT_伝票内税対象金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.伝票内税対象金額_軽減税率対象       = W_消費税計算_伝票単位HF.OUT_伝票内税対象金額_軽減税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.伝票内税消費税金額_標準税率対象     = W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額_標準税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.伝票内税消費税金額_軽減税率対象     = W_消費税計算_伝票単位HF.OUT_伝票内税消費税金額_軽減税率対象"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.伝票非課税対象金額                  = W_消費税計算_伝票単位HF.OUT_伝票非課税対象金額"						
    xSql = xSql & " , TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.店舗伝票非課税対象金額              = W_消費税計算_伝票単位HF.OUT_店舗伝票非課税対象金額"						
    xSql = xSql & " FROM TMP_入出荷予定伝票_即受追加ｻﾌﾞHF"
    xSql = xSql & "   INNER JOIN ("
    xSql = xSql & "     SELECT"
    xSql = xSql & "     作成日時"
    xSql = xSql & "     , AspitID"
    xSql = xSql & " 	, IN_企業CD"
    xSql = xSql & " 	, IN_企業伝票番号"
    xSql = xSql & " 	, IN_伝票種類区分"
    xSql = xSql & " 	, IN_仕入先CD"
    xSql = xSql & "     , OUT_消費税率"						
    xSql = xSql & "     , OUT_伝票内税消費税金額"						
    xSql = xSql & "     , OUT_店舗伝票内税消費税金額"						
    xSql = xSql & "     , OUT_消費税率_軽減"						
    xSql = xSql & "     , OUT_店舗伝票内税対象金額"						
    xSql = xSql & "     , OUT_店舗伝票内税対象金額_標準税率対象"						
    xSql = xSql & "     , OUT_店舗伝票内税対象金額_軽減税率対象"						
    xSql = xSql & "     , OUT_店舗伝票内税消費税金額_標準税率対象"						
    xSql = xSql & "     , OUT_店舗伝票内税消費税金額_軽減税率対象"						
    xSql = xSql & "     , OUT_伝票内税対象金額"						
    xSql = xSql & "     , OUT_伝票内税対象金額_標準税率対象"						
    xSql = xSql & "     , OUT_伝票内税対象金額_軽減税率対象"						
    xSql = xSql & "     , OUT_伝票内税消費税金額_標準税率対象"						
    xSql = xSql & "     , OUT_伝票内税消費税金額_軽減税率対象"						
    xSql = xSql & "     , OUT_伝票非課税対象金額"						
    xSql = xSql & "     , OUT_店舗伝票非課税対象金額"						
    xSql = xSql & "     FROM W_消費税計算_伝票単位HF WITH(NOLOCK)"
    xSql = xSql & "   ) W_消費税計算_伝票単位HF"
    xSql = xSql & "   ON W_消費税計算_伝票単位HF.AspitID = ?"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.作成日時 = W_消費税計算_伝票単位HF.作成日時"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.企業CD = W_消費税計算_伝票単位HF.IN_企業CD"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.企業伝票番号 = W_消費税計算_伝票単位HF.IN_企業伝票番号"
    xSql = xSql & "   AND TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.仕入先CD = W_消費税計算_伝票単位HF.IN_仕入先CD"
    xSql = xSql & "   AND W_消費税計算_伝票単位HF.IN_伝票種類区分 = 1"
    xSql = xSql & " WHERE TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.SESSIONID = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.作成日時 = ?"
    xSql = xSql & " AND TMP_入出荷予定伝票_即受追加ｻﾌﾞHF.ｻｰﾊﾞｰ名 = ?"

    Call xParameterList.AddVarchar(vAspitID, 60)                'AspitID
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(apstrServerName, 20)         'ｻｰﾊﾞｰ名
        
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdate_TMP_NyuShukkaYoteiF:[TMP_入出荷予定伝票_即受追加ｻﾌﾞHF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function        
    End If
        
    xParameterList.Clear()

    afUpdate_TMP_NyuShukkaYoteiF = True

End Function

Function afInsert_S_NyuShukkaYoteiF(ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : afInsert_S_NyuShukkaYoteiF
'*  機能概要    : S_入出荷予定伝票(HF/MF/ｻﾌﾞHF)の登録
'*  引数        : vUpdateDateTime   ：更新日時
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afInsert_S_NyuShukkaYoteiF = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_S_NyuShukkaYoteiF")
    
    Set xParameterList = New ParameterList
    
    '[S_入出荷予定伝票MF]の登録
    xSql = ""
    xSql = xSql & " INSERT INTO [S_入出荷予定伝票MF] ("
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[行番号] "
    xSql = xSql & " ,[企業食材CD] "
    xSql = xSql & " ,[業者食材CD] "
    xSql = xSql & " ,[発注数量] "
    xSql = xSql & " ,[出荷数量] "
    xSql = xSql & " ,[仕入数量] "
    xSql = xSql & " ,[店舗仕入単価] "
    xSql = xSql & " ,[店舗仕入金額] "
    xSql = xSql & " ,[仕入単価] "
    xSql = xSql & " ,[仕入金額] "
    xSql = xSql & " ,[摘要CD] "
    xSql = xSql & " ,[摘要文言] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ,[消費税区分] "
    xSql = xSql & " ,[消費税率区分] "
    xSql = xSql & " ,[税抜単価] "
    xSql = xSql & " ,[店舗税抜単価] "
    xSql = xSql & " ,[単価消費税] "
    xSql = xSql & " ,[店舗単価消費税] "
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[行番号] "
    xSql = xSql & " ,[企業食材CD] "
    xSql = xSql & " ,[業者食材CD] "
    xSql = xSql & " ,[発注数量] "
    xSql = xSql & " ,[出荷数量] "
    xSql = xSql & " ,[仕入数量] "
    xSql = xSql & " ,[店舗仕入単価] "
    xSql = xSql & " ,[店舗仕入金額] "
    xSql = xSql & " ,[仕入単価] "
    xSql = xSql & " ,[仕入金額] "
    xSql = xSql & " ,[摘要CD] "
    xSql = xSql & " ,[摘要文言] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ,[消費税区分] "
    xSql = xSql & " ,[消費税率区分] "
    xSql = xSql & " ,[税抜単価] "
    xSql = xSql & " ,[店舗税抜単価] "
    xSql = xSql & " ,[単価消費税] "
    xSql = xSql & " ,[店舗単価消費税] "
    xSql = xSql & " FROM [TMP_入出荷予定伝票_即受追加MF] "
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
    Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_S_NyuShukkaYoteiF:[S_入出荷予定伝票MF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    
    xParameterList.Clear()
    
    '[S_入出荷予定伝票HF]の登録
    xSql = ""
    xSql = xSql & " INSERT INTO [S_入出荷予定伝票HF] ("
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[元企業伝票番号] "
    xSql = xSql & " ,[仕入先伝票番号] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[仕入先営業所CD] "
    xSql = xSql & " ,[科目CD] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[仕入日] "
    xSql = xSql & " ,[精算仕入日] "
    xSql = xSql & " ,[検品区分] "
    xSql = xSql & " ,[伝票区分] "
    xSql = xSql & " ,[支払区分] "
    xSql = xSql & " ,[出荷確定ﾌﾗｸﾞ] "
    xSql = xSql & " ,[出荷修正ﾌﾗｸﾞ] "
    xSql = xSql & " ,[検品ﾌﾗｸﾞ] "
    xSql = xSql & " ,[明細件数] "
    xSql = xSql & " ,[店舗伝票合計金額] "
    xSql = xSql & " ,[店舗伝票外税対象金額] "
    xSql = xSql & " ,[店舗伝票外税消費税金額] "
    xSql = xSql & " ,[伝票合計金額] "
    xSql = xSql & " ,[伝票外税対象金額] "
    xSql = xSql & " ,[伝票外税消費税金額] "
    xSql = xSql & " ,[伝票発行区分] "
    xSql = xSql & " ,[検品日時] "
    xSql = xSql & " ,[更新ﾌﾗｸﾞ] "
    xSql = xSql & " ,[摘要設定] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ,[返品元年月] "						
    xSql = xSql & " ,[旧税率ﾌﾗｸﾞ] "						
    xSql = xSql & " ,[店舗伝票外税対象金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票外税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[店舗伝票外税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票外税消費税金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票外税対象金額_標準税率対象] "						
    xSql = xSql & " ,[伝票外税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票外税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[伝票外税消費税金額_軽減税率対象] "						
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[元企業伝票番号] "
    xSql = xSql & " ,[仕入先伝票番号] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[仕入先営業所CD] "
    xSql = xSql & " ,[科目CD] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[仕入日] "
    xSql = xSql & " ,[精算仕入日] "
    xSql = xSql & " ,[検品区分] "
    xSql = xSql & " ,[伝票区分] "
    xSql = xSql & " ,[支払区分] "
    xSql = xSql & " ,[出荷確定ﾌﾗｸﾞ] "
    xSql = xSql & " ,[出荷修正ﾌﾗｸﾞ] "
    xSql = xSql & " ,[検品ﾌﾗｸﾞ] "
    xSql = xSql & " ,[明細件数] "
    xSql = xSql & " ,[店舗伝票合計金額] "
    xSql = xSql & " ,[店舗伝票外税対象金額] "
    xSql = xSql & " ,[店舗伝票外税消費税金額] "
    xSql = xSql & " ,[伝票合計金額] "
    xSql = xSql & " ,[伝票外税対象金額] "
    xSql = xSql & " ,[伝票外税消費税金額] "
    xSql = xSql & " ,[伝票発行区分] "
    xSql = xSql & " ,[検品日時] "
    xSql = xSql & " ,[更新ﾌﾗｸﾞ] "
    xSql = xSql & " ,[摘要設定] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ,[返品元年月] "						
    xSql = xSql & " ,[旧税率ﾌﾗｸﾞ] "						
    xSql = xSql & " ,[店舗伝票外税対象金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票外税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[店舗伝票外税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票外税消費税金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票外税対象金額_標準税率対象] "						
    xSql = xSql & " ,[伝票外税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票外税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[伝票外税消費税金額_軽減税率対象] "
    xSql = xSql & " FROM [TMP_入出荷予定伝票_即受追加HF] "
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
    Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_S_NyuShukkaYoteiF:[S_入出荷予定伝票HF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    
    xParameterList.Clear()
    
    '[S_入出荷予定伝票ｻﾌﾞHF]の登録
    xSql = ""
    xSql = xSql & " INSERT INTO [S_入出荷予定伝票ｻﾌﾞHF] ("
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " ,[消費税率] "
    xSql = xSql & " ,[ﾋﾟｯｷﾝｸﾞ日] "
    xSql = xSql & " ,[伝票内税消費税金額] "
    xSql = xSql & " ,[店舗伝票内税消費税金額] "
    xSql = xSql & " ,[追加配送区分] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ,[消費税率_軽減] "						
    xSql = xSql & " ,[店舗伝票内税対象金額] "						
    xSql = xSql & " ,[店舗伝票内税対象金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票内税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[店舗伝票内税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票内税消費税金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票内税対象金額] "						
    xSql = xSql & " ,[伝票内税対象金額_標準税率対象] "						
    xSql = xSql & " ,[伝票内税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票内税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[伝票内税消費税金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票非課税対象金額] "						
    xSql = xSql & " ,[店舗伝票非課税対象金額] "						
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " ,[消費税率] "
    xSql = xSql & " ,[ﾋﾟｯｷﾝｸﾞ日] "
    xSql = xSql & " ,[伝票内税消費税金額] "
    xSql = xSql & " ,[店舗伝票内税消費税金額] "
    xSql = xSql & " ,1 AS 追加配送区分 "    '※追加配送
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ,[消費税率_軽減] "						
    xSql = xSql & " ,[店舗伝票内税対象金額] "						
    xSql = xSql & " ,[店舗伝票内税対象金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票内税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[店舗伝票内税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[店舗伝票内税消費税金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票内税対象金額] "						
    xSql = xSql & " ,[伝票内税対象金額_標準税率対象] "						
    xSql = xSql & " ,[伝票内税対象金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票内税消費税金額_標準税率対象] "						
    xSql = xSql & " ,[伝票内税消費税金額_軽減税率対象] "						
    xSql = xSql & " ,[伝票非課税対象金額] "						
    xSql = xSql & " ,[店舗伝票非課税対象金額] "	
    xSql = xSql & " FROM [TMP_入出荷予定伝票_即受追加ｻﾌﾞHF] "
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    xSql = xSql & " AND [ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
    Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_S_NyuShukkaYoteiF:[S_入出荷予定伝票ｻﾌﾞHF](function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsert_S_NyuShukkaYoteiF = True

End Function

Function afInsert_G_NyukaYoteiF(ByVal vCreateDateTime _
                               ,ByVal vTenpoCD _
                               ,ByVal vBumonCD _
                               ,ByVal vZenBumonFlag _
                               ,ByVal vShiiresakiCD _
                               ,ByVal vHaisoBumonCD _
                               ,ByVal vHaisoPatternCD _
                               ,ByVal vNohinDate _
                               ,ByVal vShukkaYoteiDate _
                               ,ByVal vPickingDate _
                               ,ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : afInsert_G_NyukaYoteiF
'*  機能概要    : [G_入荷予定F]の登録
'*  引数        : vCreateDateTime   ：作成日時
'*              : vTenpoCD          ：店舗CD
'*              : vBumonCD          ：部門CD
'*              : vZenBumonFlag     ：全部門フラグ
'*              : vShiiresakiCD     ：仕入先CD
'*              : vHaisoBumonCD     ：配送部門CD
'*              : vHaisoPatternCD   ：配送パターンCD
'*              : vNohinDate        ：納品日 
'*              : vShukkaYoteiDate  ：出荷予定日
'*              : vPickingDate      ：ﾋﾟｯｷﾝｸﾞ日
'*              : vUpdateDateTime   ：更新日時
'*  戻り値      : 正常時：処理件数
'*              : 異常時：-99
'*  備考        : 
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.6   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afInsert_G_NyukaYoteiF = -99
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_G_NyukaYoteiF")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & " INSERT INTO [G_入荷予定F] ("
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[科目CD] "
    xSql = xSql & " ,[配送部門CD] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[受注日] "
    xSql = xSql & " ,[出荷予定日] "
    xSql = xSql & " ,[納品日] "
    xSql = xSql & " ,[ﾋﾟｯｷﾝｸﾞ日] "
    xSql = xSql & " ,[企業食材CD] "
    xSql = xSql & " ,[発注ﾛｯﾄ数] "
    xSql = xSql & " ,[発注数量] "
    xSql = xSql & " ,[発注単価] "
    xSql = xSql & " ,[発注金額] "
    xSql = xSql & " ,[出荷数量] "
    xSql = xSql & " ,[出荷金額] "
    xSql = xSql & " ,[振替ID] "
    xSql = xSql & " ,[振替確定ﾌﾗｸﾞ] "
    xSql = xSql & " ,[振替確定日時] "
    xSql = xSql & " ,[伝票発行区分] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,CASE "
    xSql = xSql & "     WHEN [指定科目CD] = 0 "
    xSql = xSql & "     THEN [科目CD] "
    xSql = xSql & "     ELSE [指定科目CD] "
    xSql = xSql & "  END                              AS 科目CD "
    xSql = xSql & " ,[配送部門CD] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[発注日] AS 受注日 "
    xSql = xSql & " ,? AS 出荷予定日 "
    xSql = xSql & " ,[納品日] "
    xSql = xSql & " ,? AS ﾋﾟｯｷﾝｸﾞ日 "
    xSql = xSql & " ,[食材CD] "
    xSql = xSql & " ,[発注量] AS 発注ﾛｯﾄ数"
    xSql = xSql & " ,ROUND([発注量] * [入数], 2) AS 発注数量 "
    xSql = xSql & " ,[単価] AS 発注単価"
    xSql = xSql & " ,ROUND([発注単価] * [発注量], 0) AS 発注金額 "
    xSql = xSql & " ,ROUND([発注量] * [入数], 2) AS 出荷数量 "
    xSql = xSql & " ,ROUND([発注単価] * [発注量], 0) AS 出荷金額 "
    xSql = xSql & " ,0 AS 振替ID "
    xSql = xSql & " ,0 AS 振替確定ﾌﾗｸﾞ "
    xSql = xSql & " ,'' AS 振替確定日時 "
    xSql = xSql & " ,0 AS 伝票発行区分 "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,? AS 更新日付 "
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " FROM [WH_発注入力更新2014] "
    xSql = xSql & " WHERE [作成日時] = ? "
    xSql = xSql & "     AND [AspitID] = ? "
    xSql = xSql & "     AND [企業CD] = ? "
    xSql = xSql & "     AND [店舗CD] = ? "
    If vZenBumonFlag = 0 Then
        xSql = xSql & "     AND [部門CD] = ? "
    End If
    xSql = xSql & "     AND [納品日] = ? "
    xSql = xSql & "     AND [仕入先CD] = ? "
    xSql = xSql & "     AND [配送部門CD] = ? "
    xSql = xSql & "     AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "     AND [発注量] > 0 "
    
    Call xParameterList.AddVarchar(vShukkaYoteiDate, 10)        '出荷予定日
    Call xParameterList.AddVarchar(vPickingDate, 10)            'ﾋﾟｯｷﾝｸﾞ日
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '更新日付
    Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    If vZenBumonFlag = 0 Then
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)          '部門CD
    End If
    Call xParameterList.AddVarchar(vNohinDate, 10)              '納品日
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_G_NyukaYoteiF(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    
    
    afInsert_G_NyukaYoteiF = cfTryCLng(xTempCnt, 0)

End Function

Function afInsert_H_HatchuF_Shiire(ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : afInsert_H_HatchuF_Shiire
'*  機能概要    : [H_発注F]の登録
'*  引数        : vUpdateDateTime   : 更新日時
'*  戻り値      : 正常時：処理件数
'*              : 異常時：-99
'*  備考        : 仕入先への発注時に使用
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode    
    
    afInsert_H_HatchuF_Shiire = -99
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_H_HatchuF_Shiire")
    
    Set xParameterList = New ParameterList
    
    
    xSql = ""
    xSql = xSql & " INSERT INTO [H_発注F] ("
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[営業所CD] "
    xSql = xSql & " ,[二次店仕入先CD] "
    xSql = xSql & " ,[本部配送部門CD] "
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[納品日] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[仕入先伝票番号] "
    xSql = xSql & " ,[科目CD] "
    xSql = xSql & " ,[企業食材CD] "
    xSql = xSql & " ,[発注数量] "
    xSql = xSql & " ,[発注金額] "
    xSql = xSql & " ,[発注締ﾌﾗｸﾞ] "
    xSql = xSql & " ,[締日時] "
    xSql = xSql & " ,[伝票発行区分] "
    xSql = xSql & " ,[摘要CD] "
    xSql = xSql & " ,[摘要文言] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  TMP_伝票HF.[企業CD] "
    xSql = xSql & " ,TMP_伝票HF.[店舗CD] "
    xSql = xSql & " ,TMP_伝票HF.[部門CD] "
    xSql = xSql & " ,TMP_伝票HF.[仕入先CD] "
    xSql = xSql & " ,TMP_伝票HF.[仕入先営業所CD] "
    xSql = xSql & " ,0 AS 二次店仕入先CD "
    xSql = xSql & " ,0 AS 本部配送部門CD "
    xSql = xSql & " ,TMP_伝票ｻﾌﾞHF.[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " ,TMP_伝票HF.[発注日] "
    xSql = xSql & " ,TMP_伝票HF.[仕入日] "
    xSql = xSql & " ,TMP_伝票HF.[企業伝票番号] "
    xSql = xSql & " ,TMP_伝票HF.[仕入先伝票番号] "
    xSql = xSql & " ,TMP_伝票MF.[発注F用科目CD] AS 科目CD" 
    xSql = xSql & " ,TMP_伝票MF.[企業食材CD] "
    xSql = xSql & " ,TMP_伝票MF.[発注数量] "
    '※通常発注時の[H_発注F].[発注金額]は、端数処理区分や端数桁数に関わらず常に『1円・切上』で登録されるので
    '　即受追加時も同じ値となるようにする
    xSql = xSql & " ,CASE WHEN TMP_伝票MF.[店舗単価適用ﾌﾗｸﾞ] = 0 "
    xSql = xSql & "       THEN CEILING(TMP_伝票MF.[仕入単価] * TMP_伝票MF.[発注数量] * TMP_伝票MF.[発注入数]) "
    xSql = xSql & "       ELSE CEILING(TMP_伝票MF.[店舗仕入単価] * TMP_伝票MF.[発注数量] * TMP_伝票MF.[発注入数]) "
    xSql = xSql & "  END AS 発注金額"
    xSql = xSql & " ,1 AS 発注締ﾌﾗｸﾞ "          '※締済の状態で登録する
    xSql = xSql & " ,TMP_伝票HF.[更新日付] "    '※締済の状態で登録する
    xSql = xSql & " ,0 AS 伝票発行区分 "
    xSql = xSql & " ,TMP_伝票MF.[摘要CD] "
    xSql = xSql & " ,TMP_伝票MF.[摘要文言] "
    xSql = xSql & " ,TMP_伝票HF.[ﾕｰｻﾞID] "
    xSql = xSql & " ,TMP_伝票HF.[更新日付] "
    
    xSql = xSql & " FROM [TMP_入出荷予定伝票_即受追加HF] AS TMP_伝票HF "
    
    xSql = xSql & " LEFT JOIN [TMP_入出荷予定伝票_即受追加MF] AS TMP_伝票MF "
    xSql = xSql & "     ON TMP_伝票MF.[企業CD] = TMP_伝票HF.[企業CD] "
    xSql = xSql & "     AND TMP_伝票MF.[企業伝票番号] = TMP_伝票HF.[企業伝票番号] "
    
    xSql = xSql & " LEFT JOIN [TMP_入出荷予定伝票_即受追加ｻﾌﾞHF] AS TMP_伝票ｻﾌﾞHF "
    xSql = xSql & "     ON TMP_伝票ｻﾌﾞHF.[企業CD] = TMP_伝票HF.[企業CD] "
    xSql = xSql & "     AND TMP_伝票ｻﾌﾞHF.[企業伝票番号] = TMP_伝票HF.[企業伝票番号] "
    
    xSql = xSql & " WHERE TMP_伝票HF.[SESSIONID] = ? "
    xSql = xSql & " AND TMP_伝票HF.[作成日時] = ? "
    xSql = xSql & " AND TMP_伝票HF.[ｻｰﾊﾞｰ名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                                       'SESSIONID
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)                                         '更新日付
    Call xParameterList.AddVarchar(apstrServerName, 20)                                         'ｻｰﾊﾞｰ名
    
    Call csSQLMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_H_HatchuF_Shiire", xSql, xParameterList)
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_H_HatchuF_Shiire(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function            
    End If
    
    Set xParameterList = Nothing
    
    afInsert_H_HatchuF_Shiire = cfTryCLng(xTempCnt,0)
    
End Function

Function afInsert_H_HatchuF_Haiso(ByVal vCreateDateTime _
                                 ,ByVal vTenpoCD _
                                 ,ByVal vBumonCD _
                                 ,ByVal vZenBumonFlag _
                                 ,ByVal vShiiresakiCD _
                                 ,ByVal vHaisoBumonCD _
                                 ,ByVal vHaisoPatternCD _
                                 ,ByVal vNohinDate _
                                 ,ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : afInsert_H_HatchuF_Haiso
'*  機能概要    : [H_発注F]の登録
'*  引数        : vCreateDateTime   ：作成日時
'*              : vTenpoCD          ：店舗CD
'*              : vBumonCD          ：部門CD
'*              : vZenBumonFlag     ：全部門フラグ
'*              : vShiiresakiCD     ：仕入先CD
'*              : vHaisoBumonCD     ：配送部門CD
'*              : vHaisoPatternCD   ：配送パターンCD
'*              : vNohinDate        ：納品日
'*              : vUpdateDateTime   : 更新日時
'*  戻り値      : 正常時：処理件数
'*              : 異常時：-99
'*  備考        : 配送部門への発注時に使用
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afInsert_H_HatchuF_Haiso = -99
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_H_HatchuF_Haiso")
    
    Set xParameterList = New ParameterList
    
    
    xSql = ""
    xSql = xSql & " INSERT INTO [H_発注F] ("
    xSql = xSql & "  [企業CD] "
    xSql = xSql & " ,[店舗CD] "
    xSql = xSql & " ,[部門CD] "
    xSql = xSql & " ,[仕入先CD] "
    xSql = xSql & " ,[営業所CD] "
    xSql = xSql & " ,[二次店仕入先CD] "
    xSql = xSql & " ,[本部配送部門CD] "
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " ,[発注日] "
    xSql = xSql & " ,[納品日] "
    xSql = xSql & " ,[企業伝票番号] "
    xSql = xSql & " ,[仕入先伝票番号] "
    xSql = xSql & " ,[科目CD] "
    xSql = xSql & " ,[企業食材CD] "
    xSql = xSql & " ,[発注数量] "
    xSql = xSql & " ,[発注金額] "
    xSql = xSql & " ,[発注締ﾌﾗｸﾞ] "
    xSql = xSql & " ,[締日時] "
    xSql = xSql & " ,[伝票発行区分] "
    xSql = xSql & " ,[摘要CD] "
    xSql = xSql & " ,[摘要文言] "
    xSql = xSql & " ,[ﾕｰｻﾞID] "
    xSql = xSql & " ,[更新日付] "
    xSql = xSql & " ) SELECT "
    xSql = xSql & "  Wk_発注入力.[企業CD] "
    xSql = xSql & " ,Wk_発注入力.[店舗CD] "
    xSql = xSql & " ,Wk_発注入力.[部門CD] "
    xSql = xSql & " ,0 AS [仕入先CD] "
    xSql = xSql & " ,0 AS [営業所CD] "
    xSql = xSql & " ,0 AS 二次店仕入先CD "
    xSql = xSql & " ,Wk_発注入力.[配送部門CD] "
    xSql = xSql & " ,Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & " ,Wk_発注入力.[発注日] "
    xSql = xSql & " ,Wk_発注入力.[納品日] "
    xSql = xSql & " ,0 AS 企業伝票番号 "
    xSql = xSql & " ,0 AS 仕入先伝票番号 "
    xSql = xSql & " ,CASE  "
    xSql = xSql & "    WHEN Wk_発注入力.[指定科目CD] = Wk_発注入力.[科目CD] "
    xSql = xSql & "    THEN 0 "
    xSql = xSql & "    ELSE Wk_発注入力.[指定科目CD] "
    xSql = xSql & "    END AS 科目CD "
    xSql = xSql & " ,Wk_発注入力.[食材CD] "
    xSql = xSql & " ,Wk_発注入力.[発注量] "
    xSql = xSql & " ,CEILING(Wk_発注入力.[単価] * Wk_発注入力.[発注量] * Wk_発注入力.[入数]) AS 発注金額"
    xSql = xSql & " ,1 AS 発注締ﾌﾗｸﾞ "          '※締済の状態で登録する
    xSql = xSql & " ,? AS 締日時 "              '※締済の状態で登録する
    xSql = xSql & " ,0 AS 伝票発行区分 "
    xSql = xSql & " ,Wk_発注入力.[摘要CD] "
    xSql = xSql & " ,Wk_発注入力.[摘要文言] "
    xSql = xSql & " ,Wk_発注入力.[ﾕｰｻﾞID] "
    xSql = xSql & " ,? AS 更新日付 "
    
    xSql = xSql & " FROM [WH_発注入力更新2014] AS Wk_発注入力 "
    xSql = xSql & " WHERE Wk_発注入力.[作成日時] = ? "
    xSql = xSql & "     AND Wk_発注入力.[AspitID] = ? "
    xSql = xSql & "     AND Wk_発注入力.[企業CD] = ? "
    xSql = xSql & "     AND Wk_発注入力.[店舗CD] = ? "
    If vZenBumonFlag = 0 Then
        xSql = xSql & "     AND Wk_発注入力.[部門CD] = ? "
    End If
    xSql = xSql & "     AND Wk_発注入力.[納品日] = ? "
    xSql = xSql & "     AND Wk_発注入力.[仕入先CD] = ? "
    xSql = xSql & "     AND Wk_発注入力.[配送部門CD] = ? "
    xSql = xSql & "     AND Wk_発注入力.[配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "     AND Wk_発注入力.[発注量] > 0 "
    
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '締日時
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '更新日付
    
    Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    If vZenBumonFlag = 0 Then
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)          '部門CD
    End If
    Call xParameterList.AddVarchar(vNohinDate, 10)              '納品日
    Call xParameterList.AddNumeric(vShiiresakiCD, 8, 0)         '仕入先CD
    Call xParameterList.AddNumeric(vHaisoBumonCD, 8, 0)         '配送部門CD
    Call xParameterList.AddNumeric(vHaisoPatternCD, 4, 0)       '配送ﾊﾟﾀｰﾝCD
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_H_HatchuF_Haiso(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function          
    End If

    Set xParameterList = Nothing
    
    afInsert_H_HatchuF_Haiso = cfTryCLng(xTempCnt,0)

End Function

Function afInsert_H_HatchuCommentF(ByVal vWkCreateTime, ByVal vUpdateDateTime)
'************************************************************************
'*  関数名      : afInsert_H_HatchuCommentF
'*  機能概要    : [H_発注ｺﾒﾝﾄF]の登録
'*  引数        : vWkCreateTime     : [WH_発注ｺﾒﾝﾄF]作成日時
'*              : vUpdateDateTime   : 更新日時
'*  戻り値      : 正常時：True
'*              : 異常時：False
'*  備考        : 仕入先への発注時のみ使用
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.4   No.253 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾                
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    Dim xAspitID                'AspitID
    
    afInsert_H_HatchuCommentF = False
    
    Call csMonitorLog("function_TuikaHatchu_vbs.asp", "afInsert_H_HatchuCommentF")
    
    Set xParameterList = New ParameterList

    
    xSql = ""
    xSql = xSql & " INSERT INTO [H_発注ｺﾒﾝﾄF] ("
    xSql = xSql & "  [企業CD]"
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[部門CD]"
    xSql = xSql & " ,[仕入先CD]"
    xSql = xSql & " ,[営業所CD]"
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & " ,[当日ﾌﾗｸﾞ]"
    xSql = xSql & " ,[納品日]"
    xSql = xSql & " ,[発注ｺﾒﾝﾄ]"
    xSql = xSql & " ,[発注日]"
    xSql = xSql & " ,[締ﾌﾗｸﾞ]"
    xSql = xSql & " ,[締日時]"
    xSql = xSql & " ,[追加配送区分]"
    xSql = xSql & " ,[ﾕｰｻﾞID]"
    xSql = xSql & " ,[更新日付]"
    xSql = xSql & " ) SELECT"
    xSql = xSql & "  [企業CD]"
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[部門CD]"
    xSql = xSql & " ,[仕入先CD]"
    xSql = xSql & " ,[営業所CD]"
    xSql = xSql & " ,[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & " ,0 AS [当日ﾌﾗｸﾞ]"
    xSql = xSql & " ,[納品日]"
    xSql = xSql & " ,[発注ｺﾒﾝﾄ]"
    xSql = xSql & " ,[発注日]"
    xSql = xSql & " ,1 AS [締ﾌﾗｸﾞ]"
    xSql = xSql & " ,? AS [締日時]"
    Call xParameterList.AddVarchar(vUpdateDateTime, 19)         '締日時
    xSql = xSql & " ,1 AS [追加配送区分]"
    xSql = xSql & " ,[ﾕｰｻﾞID]"
    xSql = xSql & " ,[更新日付]"
    xSql = xSql & " FROM [WH_発注ｺﾒﾝﾄF]"
    xSql = xSql & " WHERE [作成日時] = ? "
    xSql = xSql & " AND [AspitID] = ? "
    xSql = xSql & " AND [締ﾌﾗｸﾞ] = 0 "
    xSql = xSql & " AND [発注ｺﾒﾝﾄ] <> '' "
    Call xParameterList.AddVarchar(vWkCreateTime, 19)           '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsert_H_HatchuCommentF(function_TuikaHatchu_vbs.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        Exit Function          
    End If
    
    Set xParameterList = Nothing
    
    afInsert_H_HatchuCommentF = True


End Function

Function afRoundNumberFormat(ByVal vKubun, ByVal vKeta, ByVal vValue)
'************************************************************************
'*  関数名      : Function afRoundNumberFormat
'*  機能概要    : 端数処理
'*  引数        : ByVal vKubun  : 端数処理区分（0:切捨、1:四捨五入、2:切上）
'*              : ByVal vKeta   : 端数桁数（1:1円、 2:10円、 3:100円）
'*              : ByVal vValue  : 処理対象の数値
'*  戻り値      : 端数処理結果
'*  備考        : 共通関数"cfRoundNumberFormat"を基に作成
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'************************************************************************
Dim xTmp
Dim xKetaSu
	
	xTmp = cfTryCCur(vValue, 0)
	
	'桁数のセット
	Select Case vKeta
	Case P_CON_FRACTIONS_KETA_1
	    xKetaSu = 1
	Case P_CON_FRACTIONS_KETA_10
	    xKetaSu = 10
	Case P_CON_FRACTIONS_KETA_100
	    xKetaSu = 100
	End Select
	
	xTmp = xTmp/xKetaSu
	
	select case vKubun
	case P_CON_FRACTIONS_ROUND_DOWN		'切捨
		xTmp = Fix(ccur(xTmp))
	case P_CON_FRACTIONS_ROUND_OFF		'四捨五入
		xTmp = FormatNumber(ccur(xTmp),0,-1,0,0)
	case P_CON_FRACTIONS_ROUND_UP		'切上
		if Fix(ccur(xTmp)) = ccur(xTmp) Then
			xTmp = vValue
		Else
			if ccur(xTmp) > 0 then
				xTmp = Fix(ccur(xTmp)) + 1
			else
				xTmp = Fix(ccur(xTmp)) - 1
			end if
		End If	
	end select
	
	xTmp = xTmp * xKetaSu
	
	afRoundNumberFormat = xTmp
	
End Function
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tur050/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_create_output_data.asp
'*  機能概要    : 選択データ出力時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
Dim apstrWorkCreateDate_PDF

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
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngMenuPhase              = apRequestDataMap.GetLng("hidMenuPhase", P_CON_MENU_URIKAKE)

    apstrWorkCreateDate_PDF     = cfSetDatetime()

    aplngTaishoDateMethod       = apRequestDataMap.GetLng("hidSelTiashoDateMethod", P_CON_TAISHO_GETSUDO)
    apdateGetsudoDate           = apRequestDataMap.GetStr("hidSelGetsudoDate")
    apdateDateFrom              = apRequestDataMap.GetStr("hidSelDateFrom")
    apdateDateTo                = apRequestDataMap.GetStr("hidSelDateTo")
    apblnIsKaikakezumi          = apRequestDataMap.GetLng("hidSelKaikakezumi", 0)
    aplngSelEigyoshoCd          = apRequestDataMap.GetLng("hidSelEigyoshoCd", 0)
    apstrSelEigyoshoNm          = apRequestDataMap.GetStr("hidSelEigyoshoNm")

    aplngSelKigyoCd             = apRequestDataMap.GetStr("hidSelKigyoCd")
    aplngSelTenpoCd             = apRequestDataMap.GetStr("hidSelTenpoCd")

    aplngKaiPageTani            = apRequestDataMap.GetLng("hidSelKaiPage", P_CON_PAGE_TANI_KIGYO)
    aplngGokeiSum               = apRequestDataMap.GetLng("hidSelGokeiSum", P_CON_GOKEI_SUM_KIGYO)
    aplngMeisaiDetail           = apRequestDataMap.GetLng("hidSelMeisaiDetail", P_CON_MEISAI_DETAIL_DENPYOSUM)
    aplngKingakuDisp            = apRequestDataMap.GetLng("hidSelKingakuDisp", P_CON_KINGAKU_DISP_HONBU)
    aplngTaxRateCalculateKubun  = apRequestDataMap.GetLng("hidSelTaxRateCalculateKubun", P_CON_TAX_RATE_CALCULATE_KUBUN_ALL)
    
    apblnIsTenpoShokei          = apRequestDataMap.GetLng("hidSelTenpoShokei"    , P_CON_CHECK_ON)
    apblnIsBumonShokei          = apRequestDataMap.GetLng("hidSelBumonShokei"    , P_CON_CHECK_ON)
    apblnIsEigyousyoShokei      = apRequestDataMap.GetLng("hidSelEigyousyoShokei", P_CON_CHECK_ON)
    apblnIsKamokuShokei         = apRequestDataMap.GetLng("hidSelKamokuShokei"   , P_CON_CHECK_OFF)
    apblnIsDenpyoShokei         = apRequestDataMap.GetLng("hidSelDenpyoShokei"   , P_CON_CHECK_ON)


    aplngFormatPage             = apRequestDataMap.GetLng("hidFormatPage",P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM)
    aplngFormatDate             = apRequestDataMap.GetLng("hidFormatDate",P_CON_FORMAT_DATE_NENGAPPI)
    aplngFormatTime             = apRequestDataMap.GetLng("hidFormatTime",P_CON_FORMAT_TIME_HH24MM)

    aplngKingakuDispFlg         = apRequestDataMap.GetLng("hidKingakuDispFlg",0)

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("選択データ出力処理")
    
    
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
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************


    '--------------------------------------------------------
    ' 明細画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Sub
    End If


    '--------------------------------------------------------
    ' テーブルの登録(L_プレビューログF・L_プレビュー検索条件F)
    '--------------------------------------------------------
    If Not aInsert_LogTable(apstrShoriId) Then
        Exit Sub
    End If
 
    '--------------------------------------------------------
    ' テーブルの登録(WU_売掛請求_検索条件_***) 
    '--------------------------------------------------------
    If Not afCreateWork_KensakuJoken() Then
        Exit Sub
    End If    

    '--------------------------------------------------------
    ' PDF作成バッチ起動 
    '--------------------------------------------------------
    If Not(afExecuteBatch(apstrShoriId)) Then
        Exit Sub
    End If



End Sub


Function afExecuteBatch(ByVal vShoriId)
'************************************************************************
'*  関数名      : Function afExecuteBatch()
'*  機能概要    : バッチ起動処理
'*  引数        : vShoriId : 処理対象の処理ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.6.9 新規作成 by 藤本
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afExecuteBatch = False
    
    'TUP060.exe (処理ID)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\TUP060\TUP060.exe"
    xExe = xExe & " """ & vShoriId & """"
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NG
        Call csWriteErrorLog("afExecuteBatch(kensakuAjax_create_output_data.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If
    
    afExecuteBatch = True
    
End Function

Function afCreateWork_KensakuJoken()
'************************************************************************
'*  関数名      : Function afCreateWork_KensakuJoken()
'*  機能概要    : 帳票出力用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    
    afCreateWork_KensakuJoken = False

    '【WU_売掛請求_検索条件】
    If Not afInsertWork_KensakuJoken() Then
        Exit Function
    End If

    '【WU_売掛請求_検索条件_選択営業所】
    If (aplngSelEigyoshoCd <> "0") Then
        If Not afInsertWork_KensakuJoken_Eigyosho() Then
            Exit Function
        End If
    End If

    '【WU_売掛請求_検索条件_選択店舗】
    If (aplngSelTenpoCd <> "0") AND (Left(aplngSelTenpoCd,2) <> "0,") Then
        If Not afInsertWork_KensakuJoken_Tenpo() Then
            Exit Function
        End If
    End If

    '【WU_売掛請求_検索条件_選択企業】
    If Not afInsertWork_KensakuJoken_Kigyo() Then
        Exit Function
    End If


    afCreateWork_KensakuJoken = True
End Function

Function afInsertWork_KensakuJoken()
'************************************************************************
'*  関数名      : Function afInsertWork_KensakuJoken()
'*  機能概要    : 検索条件保持用ワークへのデータINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xEigyoshoCnt

    afInsertWork_KensakuJoken = False
    
    Set xParameterList = New ParameterList


    'M_仕入先営業所の件数を取得
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & " FROM [M_仕入先営業所] WITH(NOLOCK)"
    xSql = xSql & " WHERE [仕入先CD] = ?"

    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)     '仕入先CD, numeric(8, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afInsertWork_KensakuJoken(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xEigyoshoCnt = xDBResult.RecordCnt
    Case SQL_DATA_NONE
        xEigyoshoCnt = 0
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

    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WU_売掛請求_検索条件] ( "
    xSql = xSql & "    [SESSIONID] "
    xSql = xSql & "  , [作成日時] "
    xSql = xSql & "  , [サーバー名] "
    xSql = xSql & "  , [日付範囲区分] "
    xSql = xSql & "  , [出力対象日From] "
    xSql = xSql & "  , [出力対象日To] "
    xSql = xSql & "  , [改ページ単位] "
    xSql = xSql & "  , [合計金額欄] "
    xSql = xSql & "  , [明細出力内容] "
    xSql = xSql & "  , [店舗小計表示] "
    xSql = xSql & "  , [部門小計表示] "
    xSql = xSql & "  , [営業所小計表示] "
    xSql = xSql & "  , [科目小計表示] "
    xSql = xSql & "  , [伝票小計表示] "
    xSql = xSql & "  , [金額表示区分] "
    xSql = xSql & "  , [消費税計算区分] "
    xSql = xSql & "  , [帳票設定_ページ番号] "
    xSql = xSql & "  , [帳票設定_出力日付] "
    xSql = xSql & "  , [帳票設定_出力時間] "
    xSql = xSql & "  , [営業所選択ﾌﾗｸﾞ] "
    xSql = xSql & "  , [店舗選択ﾌﾗｸﾞ] "
    xSql = xSql & "  , [帳合仕入先フラグ] "

    xSql = xSql & ") VALUES ( "
    xSql = xSql & "   ?  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19)         '作成日時, varchar(19)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)                 'サーバー名, varchar(20)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(aplngTaishoDateMethod, 8, 0)         '日付範囲区分, numeric(1, 0)
    If (aplngTaishoDateMethod = P_CON_TAISHO_GETSUDO) Then
    '月度指定
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(apdateGetsudoDate & "/01", 20)   '出力対象日From, varchar(10)
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar("", 20)                          '出力対象日To, varchar(10)
    Else
    '範囲指定
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(apdateDateFrom, 20)              '出力対象日From, varchar(10)
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(apdateDateTo, 20)                '出力対象日To, varchar(10)
    End If

    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(aplngKaiPageTani, 1, 0)              '改ページ単位 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(aplngGokeiSum, 1, 0)                 '合計金額欄 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(aplngMeisaiDetail, 1, 0)             '明細出力内容 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(apblnIsTenpoShokei, 1, 0)            '店舗小計表示 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(apblnIsBumonShokei, 1, 0)            '部門小計表示 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(apblnIsEigyousyoShokei, 1, 0)        '営業所小計表示 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(apblnIsKamokuShokei, 1, 0)           '科目小計表示 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(apblnIsDenpyoShokei, 1, 0)           '伝票小計表示 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(aplngKingakuDisp, 1, 0)              '金額表示区分 , numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(aplngTaxRateCalculateKubun, 1, 0)    '消費税計算区分 , numeric(1,0)

    If (aplngMenuPhase = P_CON_MENU_URIKAKE) Then
    '売掛元帳
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(aplngFormatPage, 1, 0)           '帳票設定_ページ番号 , numeric(1,0) 
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(aplngFormatDate, 1, 0)           '帳票設定_出力日付 , numeric(1,0) 
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(aplngFormatTime, 1, 0)           '帳票設定_出力時間 , numeric(1,0) 

    Else
    '請求書
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM, 1, 0)  '帳票設定_ページ番号 , numeric(1,0) 
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(P_CON_FORMAT_DATE_NENGAPPI, 1, 0)                '帳票設定_出力日付 , numeric(1,0) 
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(P_CON_FORMAT_TIME_HH24MM, 1, 0)                  '帳票設定_出力時間 , numeric(1,0) 

    End If

    xSql = xSql & " , ? "
    If (xEigyoshoCnt = 0) Then
        '営業所設定なしの仕入先は0：選択なしをセット
        Call xParameterList.AddNumeric(0, 1, 0)                             '営業所選択ﾌﾗｸﾞ , numeric(1,0)
    Else
        '営業所設定ありの仕入先
        If (aplngSelEigyoshoCd = "0") Then
            Call xParameterList.AddNumeric(0, 1, 0)                         '営業所選択ﾌﾗｸﾞ , numeric(1,0)
        Else
            Call xParameterList.AddNumeric(1, 1, 0)                         '営業所選択ﾌﾗｸﾞ , numeric(1,0)
        End If
    End If

    xSql = xSql & " , ? "
    If (aplngSelTenpoCd = "0") or (Left(aplngSelTenpoCd,2) = "0,")  Then
        Call xParameterList.AddNumeric(0, 1, 0)                         '店舗選択ﾌﾗｸﾞ , numeric(1,0)
    Else
        Call xParameterList.AddNumeric(1, 1, 0)                         '店舗選択ﾌﾗｸﾞ , numeric(1,0)
    End If

    '帳合仕入先フラグ
    If apblnIsChoai Then
        xSql = xSql & " , 1 "
    Else
        xSql = xSql & " , 0 "
    End If

    xSql = xSql & " ) "
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_KensakuJoken(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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

    afInsertWork_KensakuJoken = True
End Function

Function afInsertWork_KensakuJoken_Kigyo()
'************************************************************************
'*  関数名      : Function afInsertWork_KensakuJoken_Kigyo()
'*  機能概要    : 検索条件保持用ワークへのデータINSERT(選択企業CD)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult

    afInsertWork_KensakuJoken_Kigyo = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO [WU_売掛請求_検索条件_選択企業] "
    xSql = xSql & " ( SESSIONID "
    xSql = xSql & " , [作成日時] "
    xSql = xSql & " , [サーバー名] "
    xSql = xSql & " , [選択企業CD] "
    xSql = xSql & " )"
    xSql = xSql & " SELECT DISTINCT "
    xSql = xSql & "   ?  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " , 企業CD "
    xSql = xSql & "FROM WU_売掛請求一覧 WITH(NOLOCK) "
    xSql = xSql & "WHERE [SESSIONID] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & "AND [作成日時] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & "AND [サーバー名] = ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(29)
    xSql = xSql & "AND [出力区分] = 1 "

        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_KensakuJoken_Kigyo(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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

    afInsertWork_KensakuJoken_Kigyo = True

End Function

Function afInsertWork_KensakuJoken_Tenpo() 
'************************************************************************
'*  関数名      : Function afInsertWork_KensakuJoken_Tenpo()
'*  機能概要    : 検索条件保持用ワークへのデータINSERT(選択店舗)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afInsertWork_KensakuJoken_Tenpo = False
    
    Set xParameterList = New ParameterList

    For xIdx = 0 To Ubound(Split(aplngSelTenpoCd,","))
        'SQL文
        xSql = ""
        xSql = xSql & " INSERT INTO [WU_売掛請求_検索条件_選択店舗] "
        xSql = xSql & " ( SESSIONID "
        xSql = xSql & " , [作成日時] "
        xSql = xSql & " , [サーバー名] "
        xSql = xSql & " , [企業CD] "
        xSql = xSql & " , [選択店舗CD] "
        xSql = xSql & " ) VALUES ( "
        xSql = xSql & "   ?  "
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19)     '作成日時, varchar(19)
        xSql = xSql & " , ? "
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(Left(Split(aplngSelTenpoCd,",")(xIdx),8), 8, 0)     '企業CD, numeric(8, 0)
        xSql = xSql & " , ? "
        Call xParameterList.AddNumeric(Right(Split(aplngSelTenpoCd,",")(xIdx),4), 4, 0)     '店舗CD, numeric(4, 0)
        xSql = xSql & " ) "
        
        'INSERT実行
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_KensakuJoken_Tenpo(kensakuAjax_create_output_data.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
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
    Next

    Set xParameterList = Nothing

    afInsertWork_KensakuJoken_Tenpo = True
End Function

Function afInsertWork_KensakuJoken_Eigyosho()
'************************************************************************
'*  関数名      : Function afInsertWork_KensakuJoken_Eigyosho()
'*  機能概要    : 検索条件保持用ワークへのデータINSERT(選択営業所CD)
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xEigyoshoCd

    afInsertWork_KensakuJoken_Eigyosho = False
    
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO [WU_売掛請求_検索条件_選択営業所] "
    xSql = xSql & " ( SESSIONID "
    xSql = xSql & " , [作成日時] "
    xSql = xSql & " , [サーバー名] "
    xSql = xSql & " , [仕入先CD] "
    xSql = xSql & " , [選択営業所CD] "
    xSql = xSql & " ) VALUES ( "
    xSql = xSql & "   ?  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19)     '作成日時, varchar(19)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)     '仕入先CD, numeric(8, 0)

    If (aplngSelEigyoshoCd = P_CON_EIGYOSHO_SETTEI_NASHI) Then
        xEigyoshoCd = 0
    Else
        xEigyoshoCd = aplngSelEigyoshoCd
    End If

    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(xEigyoshoCd, 3, 0)     '選択営業所CD, numeric(3, 0)
    xSql = xSql & " ) "
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_KensakuJoken_Eigyosho(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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

    afInsertWork_KensakuJoken_Eigyosho = True

End Function

Function aInsert_LogTable(ByRef rstrShoriId)
'************************************************************************
'*  関数名      : Function aInsert_LogTable
'*  機能概要    : プレビューテーブルの登録
'*  引数        : rstrShoriId：処理ID
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 17.7.31  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) 請求書・売掛元帳の機能改修 by 力久
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'************************************************************************
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xIdx
Dim xKensakuJokenchi
Dim xShutsuryokuCnt

Const IDX_TAISHOBI  = 1 '対象日
Const IDX_EIGYOSHO  = 2 '営業所名
Const IDX_KIGYO     = 3 '企業名
Const IDX_OUTPUT_KIGYO   = 4 '出力企業

Const IDX_TENPO                 = 5 '店舗名
Const IDX_TAX_CALCULATE_KUBUN   = 6 '消費税計算区分
Const IDX_GOKEI                 = 7 '合計金額欄
Const IDX_KAIPAGE               = 8 '改ページ単位
Const IDX_MEISAI                = 9 '明細出力内容
Const IDX_SHOKEI                = 10 '小計表示
Const IDX_KINGAKU               = 11 '金額表示区分
Dim xMinColumn
    xMinColumn = IDX_TAISHOBI
Dim xMaxColumn
    xMaxColumn = IDX_KINGAKU

    
    aInsert_LogTable = False
    
    Set xParameterList = New ParameterList

    '--------------------------------------------------
    ' [L_プレビューログF]を登録
    '--------------------------------------------------
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [L_プレビューログF] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[サーバー名]"
    xSql = xSql & ",[ProgramId]"
    xSql = xSql & ",[実行ﾕｰｻﾞID]"
    xSql = xSql & ",[ComType]"
    xSql = xSql & ",[ComCD]"
    xSql = xSql & ",[BrcCD]"

    xSql = xSql & ") "
    xSql = xSql & "VALUES"
    xSql = xSql & "( "
    xSql = xSql & "  ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19) '作成日時, varchar(19)
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar("tur050_" & aplngMenuPhase, 20)          'ProgramId, varchar(8)
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 20)  '<実行ﾕｰｻﾞID, varchar(8),>
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(apstrComType, 20)  '<ComType, numeric(1,0),>
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(aplngLogonShiiresakiCd, 20) '<ComCD, numeric(8,0),>
    xSql = xSql & ", ?"
    Call xParameterList.AddVarchar(aplngLogonEigyoshoCd, 20) '<BrcCD, numeric(4,0),>
    xSql = xSql & ") "
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "aInsert_LogTable(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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


    'SQL文(IDの取得)
    xSql = "SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [L_プレビューログF]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "aInsert_LogTable(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrShoriId = CStr(xDBResult.FirstData)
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

    '出力対象企業の件数を取得
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WU_売掛請求一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] > 0"
    xSql = xSql & " AND [出力区分] = 1"

    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20) 'サーバー名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "aInsert_LogTable(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        xShutsuryokuCnt = CLng(xDBResult.FirstData) - 1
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

    '--------------------------------------------------
    ' [L_プレビュー検索条件F]へ検索条件内容(10項目)を登録
    '--------------------------------------------------
    For xIdx = xMinColumn To xMaxColumn
        xParameterList.Clear()

        'SQL文
        xSql = ""
        xSql = xSql & "INSERT INTO [L_プレビュー検索条件F] "
        xSql = xSql & "([処理ID]"
        xSql = xSql & ",[表示順]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[検索条件名]"
        xSql = xSql & ",[検索条件値]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ? AS 処理ID"
        Call xParameterList.AddNumeric(rstrShoriId, 32, 0)
        xSql = xSql & ",? AS 表示順"
        Call xParameterList.AddNumeric(xIdx, 2, 0)
        xSql = xSql & ",? AS 作成日時 "
        Call xParameterList.AddVarchar(apstrWorkCreateDate_PDF, 19)     '<作成日時, varchar(19),>

        Select Case xIdx
        Case IDX_TAISHOBI   
        '【対象日】

            xSql = xSql & ",? AS 検索条件名"
            xSql = xSql & ",? AS 検索条件値"

            Call xParameterList.AddVarchar("対象日", 20)

            If (aplngTaishoDateMethod = P_CON_TAISHO_GETSUDO) Then
            '月度指定
                xKensakuJokenchi = Replace(apdateGetsudoDate,"/","年") & "月度"
                If (apblnIsKaikakezumi = P_CON_CHECK_ON) Then
                    xKensakuJokenchi = xKensakuJokenchi & "（買掛締済企業のみ）"
                End If
            Else
            '範囲指定
                xKensakuJokenchi = cfFormatDateNengappi(apdateDateFrom) & "～" & cfFormatDateNengappi(apdateDateTo)
            End If

            Call xParameterList.AddVarchar(xKensakuJokenchi, 100)


        Case IDX_EIGYOSHO
        '【営業所名】
            xSql = xSql & ",? AS 検索条件名"
            xSql = xSql & ",? AS 検索条件値"

            Call xParameterList.AddVarchar("営業所名", 20)
            Call xParameterList.AddVarchar(apstrSelEigyoshoNm, 100)


        Case IDX_KIGYO      
        '【企業名】
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("企業名", 20)

           If (Left(aplngSelKigyoCd,1) = "0") OR (Left(aplngSelKigyoCd,2) = "0,") Then
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("全ての企業", 100)
            Else
                 xSql = xSql & " ,M_企業.企業略称 "
                If UBound(Split(aplngSelKigyoCd,",")) > 0 Then
                    xSql = xSql & "+ '　他" & UBound(Split(aplngSelKigyoCd,",")) & "企業' "
                End If
                xSql = xSql & "FROM M_企業 WITH(NOLOCK) "
                '画面の選択企業CDの条件
                xSql = xSql & " WHERE M_企業.企業CD  = ?"
                Call xParameterList.AddNumeric(Split(aplngSelKigyoCd,",")(0), 8, 0)    '企業CD

            End If

        Case IDX_OUTPUT_KIGYO
        '【出力企業】

            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("出力企業", 20)

            xSql = xSql & " ,M_企業.企業略称 "
          
            If (xShutsuryokuCnt > 0) Then
                xSql = xSql & "+ '　他" & xShutsuryokuCnt & "企業' "
            End If

            xSql = xSql & "FROM M_企業 WITH(NOLOCK) "
            xSql = xSql & "LEFT JOIN ( "
            xSql = xSql & "     SELECT TOP 1 * "
            xSql = xSql & "     FROM WU_売掛請求一覧 WITH(NOLOCK)"
            xSql = xSql & "     WHERE [SESSIONID] = ? "
            Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
            xSql = xSql & "     AND [作成日時] = ?"
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
            xSql = xSql & "     AND [サーバー名] = ?"
            Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(29)
            xSql = xSql & "     AND [出力区分] = 1 "

            xSql = xSql & "     ORDER BY 企業CD "
            xSql = xSql & ") WU_売掛請求一覧 "
            xSql = xSql & "ON  M_企業.企業CD = WU_売掛請求一覧.企業CD "
    
            xSql = xSql & " WHERE [SESSIONID] = ?"
            Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
            xSql = xSql & " AND [作成日時] = ?"
            Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
            xSql = xSql & " AND [サーバー名] = ?"
            Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(29)
            xSql = xSql & " AND [出力区分] = 1 "


        Case IDX_TENPO      
        '【店舗名】
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("店舗名", 20)

            If (aplngSelTenpoCd = "0") OR (Left(aplngSelTenpoCd,2) = "0,") Then
                xSql = xSql & ",? AS 検索条件値"
                Call xParameterList.AddVarchar("全ての店舗", 100)
            Else

                xSql = xSql & ",店舗名称 "
                If UBound(Split(aplngSelTenpoCd,",")) > 0 Then
                    xSql = xSql & "+ '　他" & UBound(Split(aplngSelTenpoCd,",")) & "店舗'"
                End If
                xSql = xSql & " AS 検索条件値"

                xSql = xSql & " FROM M_店舗 WITH(NOLOCK) "
                xSql = xSql & " Where 企業CD = ?"
                Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0)    '企業CD

                xSql = xSql & " AND   店舗CD = ?"
                Call xParameterList.AddNumeric(right(Split(aplngSelTenpoCd,",")(0),4), 4, 0)    '店舗CD

            End If
        Case IDX_TAX_CALCULATE_KUBUN      
        '【消費税計算区分】
            xSql = xSql & ",? AS 検索条件名"
            Call xParameterList.AddVarchar("消費税計算区分", 20)
            xSql = xSql & ",? AS 検索条件値"

            Select Case aplngTaxRateCalculateKubun
                Case P_CON_TAX_RATE_CALCULATE_KUBUN_ALL
                    Call xParameterList.AddVarchar("全て", 100)
                Case P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO
                    Call xParameterList.AddVarchar("企業請求単位", 100)
                Case P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO
                    Call xParameterList.AddVarchar("店舗請求単位", 100)
                Case P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON
                    Call xParameterList.AddVarchar("部門請求単位", 100)
                Case P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO
                    Call xParameterList.AddVarchar("営業所請求単位", 100)
                Case P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO
                    Call xParameterList.AddVarchar("伝票", 100)
            End Select

        Case IDX_KAIPAGE    
        '【改ページ単位】

            Select Case Clng(aplngKaiPageTani)
            Case P_CON_PAGE_TANI_KIGYO
            '企業単位
                xKensakuJokenchi = "企業単位"
            Case P_CON_PAGE_TANI_TENPO
            '店舗単位
                xKensakuJokenchi = "店舗単位"
            Case P_CON_PAGE_TANI_BUMON
            '部門単位
                xKensakuJokenchi = "部門単位"
            Case P_CON_PAGE_TANI_EIGYOUSYO
            '営業所単位
                xKensakuJokenchi = "営業所単位"
            End Select    

            xSql = xSql & ",? AS 検索条件名"
            xSql = xSql & ",? AS 検索条件値"

            Call xParameterList.AddVarchar("改ページ単位", 20)
            Call xParameterList.AddVarchar(xKensakuJokenchi, 100)


        Case IDX_GOKEI      
        '【合計金額欄】

            Select Case Clng(aplngGokeiSum)
            Case P_CON_GOKEI_SUM_KIGYO
            '企業単位
                xKensakuJokenchi = "企業単位"
            Case P_CON_GOKEI_SUM_TENPO
            '店舗単位
                xKensakuJokenchi = "店舗単位"
            Case P_CON_GOKEI_SUM_BUMON
            '部門単位
                xKensakuJokenchi = "部門単位"
            Case P_CON_GOKEI_SUM_EIGYOUSYO
            '営業所単位
                xKensakuJokenchi = "営業所単位"
            End Select

            xSql = xSql & ",? AS 検索条件名"
            xSql = xSql & ",? AS 検索条件値"

            Call xParameterList.AddVarchar("合計金額欄", 20)
            Call xParameterList.AddVarchar(xKensakuJokenchi, 100)


        Case IDX_MEISAI     
        '【明細出力内容】

            Select Case Clng(aplngMeisaiDetail)
            Case P_CON_MEISAI_DETAIL_TENPOSUM
            '＜店舗合計＞
                xKensakuJokenchi = "店舗合計"
            Case P_CON_MEISAI_DETAIL_BUMONSUM
            '＜部門合計＞
                xKensakuJokenchi = "部門合計"
            Case P_CON_MEISAI_DETAIL_EIGYOUSYOSUM
            '＜営業所合計＞
                xKensakuJokenchi = "営業所合計"
            Case P_CON_MEISAI_DETAIL_DENPYOSUM
            '＜伝票合計(店舗部門順)＞
                xKensakuJokenchi = "伝票合計(店舗部門順)"
            Case P_CON_MEISAI_DETAIL_DENPYOSHIIRESUM
            '＜伝票合計(仕入先営業所順)＞
                xKensakuJokenchi = "伝票合計(仕入先営業所順)"
            Case P_CON_MEISAI_DETAIL_DENPYO
            '＜伝票明細(店舗部門順)＞
                xKensakuJokenchi = "伝票明細(店舗部門順)"
            Case P_CON_MEISAI_DETAIL_DENPYOSHIIRE
            '＜伝票明細(仕入先営業所順)＞
                xKensakuJokenchi = "伝票明細(仕入先営業所順)"
            End Select

            xSql = xSql & ",? AS 検索条件名"
            xSql = xSql & ",? AS 検索条件値"

            Call xParameterList.AddVarchar("明細出力内容", 20)
            Call xParameterList.AddVarchar(xKensakuJokenchi, 100)

        Case IDX_SHOKEI     
        '【小計表示】
            xKensakuJokenchi = ""

            '＜店舗小計表示＞
            If (apblnIsTenpoShokei = P_CON_CHECK_ON) Then
                xKensakuJokenchi = "店舗小計表示"
            End If

            '＜部門小計表示＞
            If (apblnIsBumonShokei = P_CON_CHECK_ON) Then
                If (xKensakuJokenchi = "") Then
                    xKensakuJokenchi = "部門小計表示"
                Else
                    xKensakuJokenchi = xKensakuJokenchi & ",部門小計表示"
                End If
            End If
    
            '＜営業所小計表示＞
            If (apblnIsEigyousyoShokei = P_CON_CHECK_ON) Then
                xKensakuJokenchi = "営業所小計表示"
            End If

            '＜科目小計表示＞
            If (aplngMenuPhase = P_CON_MENU_SEIKYUSHO) Then
                If (apblnIsKamokuShokei = P_CON_CHECK_ON) Then
                    If (xKensakuJokenchi = "") Then
                        xKensakuJokenchi = "科目小計表示"
                    Else
                        xKensakuJokenchi = xKensakuJokenchi & ",科目小計表示"
                    End If
                End If
            End If

            '＜伝票小計表示＞
            If (apblnIsDenpyoShokei = P_CON_CHECK_ON) Then
                If (xKensakuJokenchi = "") Then
                    xKensakuJokenchi = "伝票小計表示"
                Else
                    xKensakuJokenchi = xKensakuJokenchi & ",伝票小計表示"
                End If
            End If

            If (xKensakuJokenchi = "") Then
                xKensakuJokenchi = "指定なし"
            End If

            xSql = xSql & ",? AS 検索条件名"
            xSql = xSql & ",? AS 検索条件値"

            Call xParameterList.AddVarchar("小計表示", 20)
            Call xParameterList.AddVarchar(xKensakuJokenchi, 100)

        Case IDX_KINGAKU    
        '【金額表示区分】


            '金額非表示の場合は登録しない
            If  (aplngKingakuDispFlg = P_CON_KINGAKU_NODISP) Then
                Exit For
            End If
        
            Select Case Clng(aplngKingakuDisp)
            Case P_CON_KINGAKU_DISP_HONBU
            '本部金額
                xKensakuJokenchi = "本部金額"
            Case P_CON_KINGAKU_DISP_TENPO
            '店舗金額
                xKensakuJokenchi = "店舗金額"
            End Select

            xSql = xSql & ",? AS 検索条件名"
            xSql = xSql & ",? AS 検索条件値"

            Call xParameterList.AddVarchar("金額表示区分", 20)
            Call xParameterList.AddVarchar(xKensakuJokenchi, 100)

        End Select

        If Not (apblnIsChoai And xIdx = IDX_EIGYOSHO) Then '帳合仕入先の場合【営業所名】は登録しない
            'INSERT実行
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "aInsert_LogTable(kensakuAjax_create_output_data.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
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
        End If

    Next


    Set xParameterList = Nothing
    
    aInsert_LogTable = True
    
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xlngRecordCnt
    Dim xIdx
    
    afUpdateWork_Input = False
    
    xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
    Call csOutputLogDebug("afUpdateWork_Input(kensakuAjax_create_output_data.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, agblnDebugMode)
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
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'************************************************************************
    Dim xlngKigyoCd
    Dim xlngShiiresakiCd
    Dim xlngOutputFlg

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_Input_Sub = False
    
    xlngKigyoCd     = apRequestDataMap.GetLng("lngKigyoCd_" & vIdx, 0)
    xlngShiiresakiCd = apRequestDataMap.GetLng("lngJuchuShiiresakiCd_" & vIdx, 0)
    xlngOutputFlg   = apRequestDataMap.GetLng("blnOutputFlg_" & vIdx, 0)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WU_売掛請求一覧] SET"
    xSql = xSql & "[出力区分] = ?"
    Call xParameterList.AddNumeric(xlngOutputFlg, 1, 0)         '削除フラグ, numeric(1, 0)
    xSql = xSql & " WHERE [SESSIONID] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(29)
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)           '企業CD, numeric(8, 0)
    If apblnIsChoai Then
        xSql = xSql & " AND [受注仕入先CD] = ?"
        Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)  '受注仕入先CD, numeric(8, 0)
    End If

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Input_Sub(kensakuAjax_create_output_data.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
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
    
    afUpdateWork_Input_Sub = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case G_CON_RESULT_CODE_UPDATED_OTHER
        '"他ユーザからの更新があったため更新できませんでした。<br />検索処理から再度行ってください。"
        xMessage = MSG_ERR052
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strShoriId"       : "<% cwStr(apstrShoriId) %>"
}
<%
End Sub
%>

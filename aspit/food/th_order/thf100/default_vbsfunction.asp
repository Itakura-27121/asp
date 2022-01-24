<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : error.asp、common.asp、default_vbs.asp、UserActionLog.aspより処理を移植
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 16.11.9  画面遷移後の、件数・金額更新追加 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************


Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case 1
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case 4
        '"企業仕入先マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業仕入先")
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Function afFormatDateNengappiYoubi(ByVal vDate)
'************************************************************************
'*  関数名      : Function afFormatDateNengappiYoubi
'*  機能概要    : 入力されたDate型オブジェクトを"yyyy年MM月dd日(WW)"形式文字列で取得する
'*  引数        : ByVal vDate : Date型オブジェクト(IN)
'*  戻り値      : "yyyy年MM月dd日(WW)"
'*  備考        : コンピュータの設定に依存しない
'*  更新履歴    : Rev 14.12.18 新規作成 by 吉村
'*              : Rev 15.1.21  バグ修正 by 吉村
'************************************************************************
    afFormatDateNengappiYoubi = DatePart("yyyy",vDate) & "年" & Right("0" & DatePart("m",vDate), 2) & "月" & Right("0" & DatePart("d",vDate), 2) & "日(" & WeekdayName(WeekDay(vDate), True) & ")"
End Function



Sub asReturn(xReturn)
'************************************************************************
'*  関数名      : Sub asReturn
'*  機能概要    : 呼び出し元にコードを返却する
'*  引数        : ByVal xReturnCode：返却コード(IN)
'*  備考        : comment_ajax.asp用に残す
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'************************************************************************
    'HTMLレスポンスの生成
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    Response.Write(xReturn)
    Response.End()
End Sub



Function afGetKessanDayGatsudoFlg(ByRef rintKessanDay, ByRef rintGatsudoFlg)
'************************************************************************
'*  関数名      : Function afGetKessanDayGatsudoFlg
'*  機能概要    : 決算日と月度ﾌﾗｸﾞを取得
'*  引数        : ByRef rintKessanDay  : 決算日(OUT)
'*              : ByRef rintGatsudoFlg : 月度ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()
    
    afGetKessanDayGatsudoFlg = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " [M_企業].[決算日]"
    xSql = xSql & ",[M_企業].[月度ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [M_企業]"
    xSql = xSql & " WHERE [M_企業].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '企業CD:Numeric(8, 0)
    
    Select Case cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKessanDayGatsudoFlg(search_vbs.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_SUCCESS
        rintKessanDay     = CLng(xTempTbl(0,0))
        rintGatsudoFlg    = CLng(xTempTbl(1,0))
        afGetKessanDayGatsudoFlg = True
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetKessanDayGatsudoFlg(search_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
    Case Else
        'SQL_NG_TIMEOUT, SQL_NG_DEADLOCK, SQL_NG
    End Select
    Set xParameterList = Nothing
    
End Function




'******
'*----- [WH_発注状況一覧2014]を更新する関数群
'******

Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映（※配送パターンリスト未登録ならばそれも登録）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：afWorkUpdate
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 サーバー名追加 by 吉村
'************************************************************************
    Dim xlngMeisaiCount             '明細行数
    Dim xarrChoiceList              '選択(配列)(0:未選択、1:選択、2:disable)
    Dim xarrShiiresakiCdList        '仕入先CD(配列)
    Dim xarrHaisouBumonCdList       '配送部門CD(配列)
    Dim xarrHaisouPatternCdList     '配送ﾊﾟﾀｰﾝCD(配列)
    Dim xarrTuikaHaisouKubunList    '追加配送区分(配列)
    Dim xlngRowNumberF
    Dim xlngRowNumberT
    Dim xIdx
    
    afUpdateWork_Input = False
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    xlngMeisaiCount             = apRequestDataMap.GetLng("lngMeisaiCount", 0)
    xarrChoiceList              = Split(apRequestDataMap.GetStr("arrChoiceList"),",")
    xarrShiiresakiCdList        = Split(apRequestDataMap.GetStr("arrShiiresakiCdList"),",")
    xarrHaisouBumonCdList       = Split(apRequestDataMap.GetStr("arrHaisouBumonCdList"),",")
    xarrHaisouPatternCdList     = Split(apRequestDataMap.GetStr("arrHaisouPatternCdList"),",")
    xarrTuikaHaisouKubunList    = Split(apRequestDataMap.GetStr("arrTuikaHaisouKubunList"),",")
    Call csWriteDebugLog("afUpdateWork_Input(default_vbsfunction.asp)", err.Description & ":xlngMeisaiCount=" & xlngMeisaiCount)
    If xlngMeisaiCount > 0 Then
        For xIdx = 0 To xlngMeisaiCount - 1
            If Not afUpdateWork_Input_Sub(xarrChoiceList(xIdx), _
                                          xarrShiiresakiCdList(xIdx), _
                                          xarrHaisouBumonCdList(xIdx), _
                                          xarrHaisouPatternCdList(xIdx), _
                                          xarrTuikaHaisouKubunList(xIdx)) Then
                Exit Function
            End If
        Next
    End If
    
    '--------------------------------------------------------
    ' 配送パターンリスト未登録ならば登録
    '--------------------------------------------------------
    If apstrSourceId = "imgCmdOrderInput" Or apstrSourceId = "CircleLink" Then
        xlngRowNumberF  = 0
        xlngRowNumberT  = 0
    Else
        If aplngPageHoukou = 1 Then
            '例：表示件数10、3ページ目から次ページ…aplngRcdNumber=20、aplngDisplayCount=10、xlngRowNumberF=31、xlngRowNumberT=40
            xlngRowNumberF  = aplngRcdNumber + aplngDisplayCount + 1
            xlngRowNumberT  = aplngRcdNumber + aplngDisplayCount + aplngDisplayCount
        Else
            '例：表示件数10、3ページ目から前ページ…aplngRcdNumber=20、aplngDisplayCount=10、xlngRowNumberF=11、xlngRowNumberT=20
            xlngRowNumberF  = aplngRcdNumber - aplngDisplayCount + 1
            xlngRowNumberT  = aplngRcdNumber
        End If
    End If
    Set apObjVbs_Order = New vbs_order_cpt
    Call apObjVbs_Order.SetRequiredItem(apstrLogName, apblnConst_DebugMode)
    If Not afUpdateWork_ForMeisaiData(xlngRowNumberF, xlngRowNumberT) Then
        Set apObjVbs_Order = Nothing
        Exit Function
    End If
    Set apObjVbs_Order = Nothing
    
    afUpdateWork_Input = True
    
End Function


Function afUpdateWork_Input_Sub(ByVal vChoice, ByVal vShiiresakiCd, ByVal vHaisouBumonCd, ByVal vHaisouPatternCd, ByVal vTuikaHaisouKubun)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vChoice           : 選択
'*              : ByVal vShiiresakiCd     : 仕入先CD
'*              : ByVal vHaisouBumonCd    : 配送部門CD
'*              : ByVal vHaisouPatternCd  : 配送パターンCD
'*              : ByVal vTuikaHaisouKubun : 追加配送区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        : afWorkUpdateから分離
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*             : Rev 21.8.11   No.253  接続APサーバー切替り対応_ASP発注入力 接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTempCnt
    Dim xIdx
    
    afUpdateWork_Input_Sub = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afUpdateWork_Input_Sub")
    
    Set xParameterList = New ParameterList
    xSql = "UPDATE WH_発注状況一覧2014 SET"
    xSql = xSql & " 選択 = ?"
    Call xParameterList.AddNumeric(vChoice, 1, 0)    '選択(0:未選択、1:選択、2:disable)
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & "   AND AspitID = ?"
    xSql = xSql & "   AND 発注日 = ?"
    xSql = xSql & "   AND 仕入先CD = ?"
    xSql = xSql & "   AND 配送部門CD = ?"
    xSql = xSql & "   AND 配送ﾊﾟﾀｰﾝCD = ?"
    xSql = xSql & "   AND 追加配送区分 = ?"
    xSql = xSql & "   AND 選択 <> 2"
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                  'AspitID
    Call xParameterList.AddVarchar(apstrHachubi, 10)                        '発注日
    Call xParameterList.AddNumeric(vShiiresakiCd ,9, 0)                     '仕入先CD
    Call xParameterList.AddNumeric(vHaisouBumonCd, 4, 0)                    '配送部門CD
    Call xParameterList.AddNumeric(vHaisouPatternCd, 4, 0)                  '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddNumeric(vTuikaHaisouKubun, 1, 0)                 '追加配送区分
    
    Call csSQLMonitorLog("default_vbsfunction.asp", "afUpdateWork_Input_Sub" , xSql, xParameterList)
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWork_Input_Sub(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWork_Input_Sub = True
    
End Function


Function afUpdateWork_ForMeisaiData(ByVal vlngRowNumberF, ByVal vlngRowNumberT)
'************************************************************************
'*  関数名      : afUpdateWork_ForMeisaiData
'*  機能概要    : 配送パターンリストを[WH_発注状況一覧2014]へ登録
'*  引数        : ByVal vlngRowNumberF : 行番号（開始）(IN)
'*              : ByVal vlngRowNumberT : 行番号（終了）(IN)
'*              : ByVal vHaisoPatternList() : 取得した配送パターンリスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 21.8.11   No.253  接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    Dim xResultTbl()
    Dim xCol
    Dim xIdx
    
    afUpdateWork_ForMeisaiData = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afUpdateWork_ForMeisaiData")
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [行番号]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[追加配送区分]"
    For xCol = 7 To 35
        xSql = xSql & ",'' AS IDX_" & xCol
    Next
    xSql = xSql & ",[店舗営業所地区CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ営業所地区CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝ店舗CD]"
    xSql = xSql & ",[祝祭日休業設定]"
    xSql = xSql & " FROM [WH_発注状況一覧2014] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                  'AspitID, nvarchar(60)
    If vlngRowNumberF > 0 Then
        xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
        Call xParameterList.AddNumeric(vlngRowNumberF, 4, 0)                '行番号, numeric(4, 0)
        Call xParameterList.AddNumeric(vlngRowNumberT, 4, 0)                '行番号, numeric(4, 0)
    End If
    xSql = xSql & " AND [データ更新フラグ] = 0"
    
    Call csSQLMonitorLog("default_vbsfunction.asp", "afUpdateWork_ForMeisaiData:1" , xSql, xParameterList)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xRecordCount, xResultTbl, "afUpdateWork_ForMeisaiData(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        If apstrSourceId = "" Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NO_DATA
        End If
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    If xRecordCount > 0 Then
        '更新用データの取得
        If Not afGetUpdateData(xResultTbl) Then
            Exit Function
        End If
        
        
        For xIdx = 0 To UBound(xResultTbl, 2)
            xParameterList.Clear()
            'SQL作成
            xSql = ""
            xSql = xSql & "UPDATE [WH_発注状況一覧2014] SET"
            xSql = xSql & " [データ更新フラグ] = 1"
            xSql = xSql & ",[選択] = ?"
            xSql = xSql & ",[締時間] = ?"
            xSql = xSql & ",[件数] = ?"
            xSql = xSql & ",[金額] = ?"
            Call xParameterList.AddNumeric(xResultTbl(7, xIdx), 1, 0)   '<選択, numeric(1,0),>
            Call xParameterList.AddVarchar(xResultTbl(8, xIdx), 5)      '<締時間, varchar(5),>
            Call xParameterList.AddNumeric(xResultTbl(9, xIdx), 8, 0)   '<件数, numeric(8,0),>
            Call xParameterList.AddNumeric(xResultTbl(10, xIdx), 12, 0) '<金額, numeric(12,0),>
            xSql = xSql & ",[当日納品日] = ?"
            xSql = xSql & ",[納品日1] = ?"
            xSql = xSql & ",[納品日2] = ?"
            xSql = xSql & ",[納品日3] = ?"
            xSql = xSql & ",[納品日4] = ?"
            xSql = xSql & ",[納品日5] = ?"
            xSql = xSql & ",[納品日6] = ?"
            xSql = xSql & ",[納品日7] = ?"
            Call xParameterList.AddVarchar(xResultTbl(11, xIdx), 7)     '<当日納品日, varchar(7),>
            Call xParameterList.AddVarchar(xResultTbl(12, xIdx), 7)     '<納品日1, varchar(7),>
            Call xParameterList.AddVarchar(xResultTbl(13, xIdx), 7)     '<納品日2, varchar(7),>
            Call xParameterList.AddVarchar(xResultTbl(14, xIdx), 7)     '<納品日3, varchar(7),>
            Call xParameterList.AddVarchar(xResultTbl(15, xIdx), 7)     '<納品日4, varchar(7),>
            Call xParameterList.AddVarchar(xResultTbl(16, xIdx), 7)     '<納品日5, varchar(7),>
            Call xParameterList.AddVarchar(xResultTbl(17, xIdx), 7)     '<納品日6, varchar(7),>
            Call xParameterList.AddVarchar(xResultTbl(18, xIdx), 7)     '<納品日7, varchar(7),>
            xSql = xSql & ",[当日発注日] = ?"
            xSql = xSql & ",[実際発注日1] = ?"
            xSql = xSql & ",[実際発注日2] = ?"
            xSql = xSql & ",[実際発注日3] = ?"
            xSql = xSql & ",[実際発注日4] = ?"
            xSql = xSql & ",[実際発注日5] = ?"
            xSql = xSql & ",[実際発注日6] = ?"
            xSql = xSql & ",[実際発注日7] = ?"
            Call xParameterList.AddVarchar(xResultTbl(19, xIdx), 10)    '<当日発注日, varchar(10),>
            Call xParameterList.AddVarchar(xResultTbl(20, xIdx), 10)    '<実際発注日1, varchar(10),>
            Call xParameterList.AddVarchar(xResultTbl(21, xIdx), 10)    '<実際発注日2, varchar(10),>
            Call xParameterList.AddVarchar(xResultTbl(22, xIdx), 10)    '<実際発注日3, varchar(10),>
            Call xParameterList.AddVarchar(xResultTbl(23, xIdx), 10)    '<実際発注日4, varchar(10),>
            Call xParameterList.AddVarchar(xResultTbl(24, xIdx), 10)    '<実際発注日5, varchar(10),>
            Call xParameterList.AddVarchar(xResultTbl(25, xIdx), 10)    '<実際発注日6, varchar(10),>
            Call xParameterList.AddVarchar(xResultTbl(26, xIdx), 10)    '<実際発注日7, varchar(10),>
            xSql = xSql & ",[当日ｺﾒﾝﾄ] = ?"
            xSql = xSql & ",[発注ｺﾒﾝﾄ1] = ?"
            xSql = xSql & ",[発注ｺﾒﾝﾄ2] = ?"
            xSql = xSql & ",[発注ｺﾒﾝﾄ3] = ?"
            xSql = xSql & ",[発注ｺﾒﾝﾄ4] = ?"
            xSql = xSql & ",[発注ｺﾒﾝﾄ5] = ?"
            xSql = xSql & ",[発注ｺﾒﾝﾄ6] = ?"
            xSql = xSql & ",[発注ｺﾒﾝﾄ7] = ?"
            Call xParameterList.AddVarchar(xResultTbl(27, xIdx), 2)     '<当日ｺﾒﾝﾄ, varchar(2),>
            Call xParameterList.AddVarchar(xResultTbl(28, xIdx), 2)     '<発注ｺﾒﾝﾄ1, varchar(2),>
            Call xParameterList.AddVarchar(xResultTbl(29, xIdx), 2)     '<発注ｺﾒﾝﾄ2, varchar(2),>
            Call xParameterList.AddVarchar(xResultTbl(30, xIdx), 2)     '<発注ｺﾒﾝﾄ3, varchar(2),>
            Call xParameterList.AddVarchar(xResultTbl(31, xIdx), 2)     '<発注ｺﾒﾝﾄ4, varchar(2),>
            Call xParameterList.AddVarchar(xResultTbl(32, xIdx), 2)     '<発注ｺﾒﾝﾄ5, varchar(2),>
            Call xParameterList.AddVarchar(xResultTbl(33, xIdx), 2)     '<発注ｺﾒﾝﾄ6, varchar(2),>
            Call xParameterList.AddVarchar(xResultTbl(34, xIdx), 2)     '<発注ｺﾒﾝﾄ7, varchar(2),>
            xSql = xSql & ",[発注コメント使用フラグ] = ?"
            Call xParameterList.AddNumeric(xResultTbl(35, xIdx), 1, 0)     '<発注コメント使用フラグ, numeric(1,0),>
            xSql = xSql & " WHERE [作成日時] = ?"
            xSql = xSql & " AND [AspitID] = ?"
            xSql = xSql & " AND [行番号] = ?"
            Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時, varchar(19)
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                  'AspitID, nvarchar(60)
            Call xParameterList.AddNumeric(xResultTbl(0, xIdx), 4, 0)               '行番号, numeric(4, 0)
            
            Call csSQLMonitorLog("default_vbsfunction.asp", "afUpdateWork_ForMeisaiData:2" , xSql, xParameterList)
            
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecordCount, "afUpdateWork_ForMeisaiData(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                If cfSystemRetryPossible(xResultCode) Then
                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                End If
                Exit Function
            End Select
        Next
    End If
    Set xParameterList = Nothing
    
    afUpdateWork_ForMeisaiData = True
    
End Function

Function afGetUpdateData(ByRef rResultTbl())
'************************************************************************
'*  関数名      : afGetUpdateData
'*  機能概要    : [WH_発注状況一覧2014]更新用データの取得
'*  引数        : ByRef rResultTbl : [WH_発注状況一覧2014]更新用データ(IN/OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    Dim xResultTbl()
    Dim xlngShiiresakiType      '仕入先 or 配送部門
    Dim xlngTuikaHaisoKubun     '通常配送 or 追加配送
    Dim xlngShiiresakiHaisouCd  '仕入先CD or 配送部門CD
    Dim xEigyoshoChikuCd        '営業所CD or 地区CD
    Dim xlngHaisouPatternCd     '配送パターンCD
    Dim xHaisouPatternEorC_Cd   '配送パターン営業所CD or 配送パターン地区CD
    Dim xHaisouPatternTenpoCd   '配送パターン店舗CD
    Dim xSpecialHoliDay         '祝祭日休業設定
    Dim xShimeTime
    Dim xHacchuCount
    Dim xHacchuKingaku
    Dim xHacchuCommentUseFlg
    Dim xDiff
    Dim xIdx
    
    afGetUpdateData = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afGetUpdateData")
    
    For xIdx = 0 To UBound(rResultTbl, 2)
        xlngShiiresakiType = cfIIf(CLng(rResultTbl(2, xIdx)) < 999999999, P_CON_SHIIRESAKI_TYPE_SHIIRESAKI, P_CON_SHIIRESAKI_TYPE_HAISOUBUMON)
        xlngTuikaHaisoKubun = CLng(rResultTbl(6, xIdx))
        xlngShiiresakiHaisouCd = cfIIf(xlngShiiresakiType = P_CON_SHIIRESAKI_TYPE_SHIIRESAKI, rResultTbl(2, xIdx), rResultTbl(3, xIdx))
        xEigyoshoChikuCd = rResultTbl(36, xIdx)
        xlngHaisouPatternCd = CLng(rResultTbl(4, xIdx))
        xHaisouPatternEorC_Cd = rResultTbl(37, xIdx)
        xHaisouPatternTenpoCd = rResultTbl(38, xIdx)
        xSpecialHoliDay = rResultTbl(39, xIdx)
        Call csWriteDebugLog("afGetUpdateData(default_vbsfunction.asp)", "xlngShiiresakiType=" & xlngShiiresakiType & ", xlngShiiresakiHaisouCd=" & xlngShiiresakiHaisouCd)
        
        '締時間取得
        If Not afGetShimeTime(xlngShiiresakiType, xlngTuikaHaisoKubun, xlngShiiresakiHaisouCd, xEigyoshoChikuCd, xlngHaisouPatternCd, xShimeTime) Then
            Exit Function
        End If
        
        '発注件数・金額取得
        xHacchuCount = 0
        xHacchuKingaku = 0
        If xShimeTime <> "" Then
            If xlngTuikaHaisoKubun = P_CON_TUIKAHAISO_KUBUN_NORMAL Then
                If Not afGetHacchuCountAndKingaku(xlngShiiresakiType, xlngShiiresakiHaisouCd, xlngHaisouPatternCd, xHacchuCount, xHacchuKingaku) Then
                    Exit Function
                End If
            End If
        End If
        
        '発注コメント使用フラグ
        xHacchuCommentUseFlg = 0
        If xlngShiiresakiType = P_CON_SHIIRESAKI_TYPE_SHIIRESAKI Then
            If Not afGetHachuCommentUseFlg(xlngShiiresakiHaisouCd, xHacchuCommentUseFlg) Then
                Exit Function
            End If
        End If
        rResultTbl( 8, xIdx) = xShimeTime       '締時間
        rResultTbl( 9, xIdx) = xHacchuCount     '件数
        rResultTbl(10, xIdx) = xHacchuKingaku   '金額
        rResultTbl(35, xIdx) = xHacchuCommentUseFlg '発注コメント使用フラグ
        
        '発注状況
        Dim xChoice             '選択(0:チェックなし、1:チェックあり、2:非表示)
        Dim xNouhinDate         '納品日（チェック用…基点日+0～7日）
        Dim xCheckHaisoPossible '配送状況
        Dim xRealHacchuDate     '実際発注日
        Dim xHachuCommentExists '発注コメントデータ有無フラグ（"" or "有")
        Dim xRequireCheck
        xChoice = 2
        xRequireCheck = False
        For xDiff = 0 To 7
            xCheckHaisoPossible = ""
            xRealHacchuDate       = ""
            xHachuCommentExists = ""
            xNouhinDate = cfFormatDateYMD(DateAdd("d", xDiff, apstrBaseDay))
            '・配送状況＆実際発注日＆選択要否の取得
            If Not afGetHacchuAndHaisouInfo(xlngShiiresakiType, xlngTuikaHaisoKubun, xlngShiiresakiHaisouCd, xEigyoshoChikuCd, xlngHaisouPatternCd, _
                                            xHaisouPatternEorC_Cd, xHaisouPatternTenpoCd, xSpecialHoliDay, xNouhinDate, xShimeTime, _
                                            xCheckHaisoPossible, xRealHacchuDate, xRequireCheck) Then
                Exit Function
            End If
            If xRequireCheck Then
                '通常配送あり、または臨時配送ありの場合、選択チェックあり
                xChoice = 1
            End If
            '・発注コメントデータ有無取得
            If xlngShiiresakiType = P_CON_SHIIRESAKI_TYPE_SHIIRESAKI And apintReqZenBumonFlag <> 1 And xHacchuCommentUseFlg = 1 Then
                If Not afGetHachuCommentExists(xlngShiiresakiHaisouCd, xlngHaisouPatternCd, xNouhinDate, xlngTuikaHaisoKubun, xHachuCommentExists) Then
                    Exit Function
                End If
            End If
            
            rResultTbl(xDiff + 11, xIdx) = xCheckHaisoPossible  '当日納品日、納品日1～納品日7
            rResultTbl(xDiff + 19, xIdx) = xRealHacchuDate      '当日発注日、実際発注日1～実際発注日7
            rResultTbl(xDiff + 27, xIdx) = xHachuCommentExists  '当日ｺﾒﾝﾄ、発注ｺﾒﾝﾄ1～発注ｺﾒﾝﾄ7
        Next
        rResultTbl( 7, xIdx) = xChoice          '選択
    Next
    
    afGetUpdateData = True
    
End Function


Function afGetShimeTime(ByVal vlngShiiresakiType, ByVal vlngTuikaHaisoKubun, ByVal vShiiresakiCd, ByVal vEigyoshoCd, ByVal vHaisoPatternCd, ByRef rShimeTime)
'************************************************************************
'*  関数名      : Function afGetShimeTime
'*  機能概要    : 締時間取得
'*  引数        : ByVal vlngShiiresakiType  : 仕入先 or 配送部門(IN)
'*              : ByVal vlngTuikaHaisoKubun : 通常配送 or 追加配送(IN)
'*              : ByVal vShiiresakiCd       : 仕入先CD or 配送部門CD(IN)
'*              : ByVal vEigyoshoCd         : 店舗営業所地区CD(IN)
'*              : ByVal vHaisoPatternCd     : 配送パターンCD(IN)
'*              : ByRef rShimeTime          : 締時間（"" or "HH:mm"）(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
    Dim xDummy
    
    afGetShimeTime = False
    
    Select Case vlngShiiresakiType
    Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
        Select Case vlngTuikaHaisoKubun
        Case P_CON_TUIKAHAISO_KUBUN_NORMAL
            rShimeTime = apObjVbs_Order.cfGetShiireShimeTime(aplngLogonKigyoCd, apintReqTenpoCd, vShiiresakiCd, vEigyoshoCd, vHaisoPatternCd, apstrReqHatchuSoteibi, xDummy)
        Case P_CON_TUIKAHAISO_KUBUN_ADDITIONAL
            rShimeTime = apObjVbs_Order.cfGetShiireShimeTime_Tuika(aplngLogonKigyoCd, apintReqTenpoCd, vShiiresakiCd, vEigyoshoCd, vHaisoPatternCd, apstrReqHatchuSoteibi, xDummy)
        End Select
    Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
        Select Case vlngTuikaHaisoKubun
        Case P_CON_TUIKAHAISO_KUBUN_NORMAL
            rShimeTime = apObjVbs_Order.cfGetHaisoShimeTime(aplngLogonKigyoCd, apintReqTenpoCd, vShiiresakiCd, vHaisoPatternCd, apstrReqHatchuSoteibi, xDummy)
        Case P_CON_TUIKAHAISO_KUBUN_ADDITIONAL
            rShimeTime = apObjVbs_Order.cfGetHaisoShimeTime_Tuika(aplngLogonKigyoCd, apintReqTenpoCd, vShiiresakiCd, vHaisoPatternCd, apstrReqHatchuSoteibi, xDummy)
        End Select
    End Select
    
    Select Case rShimeTime
    Case SQL_NG
        '処理エラー
        Call csWriteErrorLog("afGetShimeTime(default_vbsfunction.asp)", "処理エラー：vlngShiiresakiType=" & vlngShiiresakiType & ", vlngTuikaHaisoKubun=" & vlngTuikaHaisoKubun)
        apintDefault_ErrCd = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    Case Else
        'データ無("") or データ有("HH:mm")
    End Select
    
    afGetShimeTime = True
    
End Function

Function afUpdateWork_KensuKingaku()
'************************************************************************
'*  関数名      : afUpdateWork_KensuKingaku
'*  機能概要    : 発注件数・金額を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 画面遷移時用
'*  更新履歴    : Rev 16.11.9  No.16_028 スマホ一発発注　他 リリース後対応・新規作成 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*              : Rev 21.8.11   No.253  接続APサーバー切替り対応_ASP発注入力 SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    Dim xResultTbl()
    Dim xIdx
    Dim xlngShiiresakiType      '仕入先 or 配送部門
    Dim xlngTuikaHaisoKubun     '通常配送 or 追加配送
    Dim xlngShiiresakiHaisouCd  '仕入先CD or 配送部門CD
    Dim xlngHaisouPatternCd     '配送パターンCD
    Dim xHacchuCount
    Dim xHacchuKingaku
    
    afUpdateWork_KensuKingaku = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [行番号]"
    xSql = xSql & ",[発注日]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[配送ﾊﾟﾀｰﾝCD]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[追加配送区分]"
    xSql = xSql & " FROM [WH_発注状況一覧2014] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                  'AspitID, nvarchar(60)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xRecordCount, xResultTbl, "afUpdateWork_ForMeisaiData(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        apintDefault_ErrCd = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    For xIdx = 0 To UBound(xResultTbl, 2)
        xlngShiiresakiType = cfIIf(CLng(xResultTbl(2, xIdx)) < 999999999, P_CON_SHIIRESAKI_TYPE_SHIIRESAKI, P_CON_SHIIRESAKI_TYPE_HAISOUBUMON)
        xlngTuikaHaisoKubun = CLng(xResultTbl(6, xIdx))
        xlngShiiresakiHaisouCd = cfIIf(xlngShiiresakiType = P_CON_SHIIRESAKI_TYPE_SHIIRESAKI, xResultTbl(2, xIdx), xResultTbl(3, xIdx))
        xlngHaisouPatternCd = CLng(xResultTbl(4, xIdx))
        
        '発注件数・金額取得
        xHacchuCount = 0
        xHacchuKingaku = 0
        If xlngTuikaHaisoKubun = P_CON_TUIKAHAISO_KUBUN_NORMAL Then
            If Not afGetHacchuCountAndKingaku(xlngShiiresakiType, xlngShiiresakiHaisouCd, xlngHaisouPatternCd, xHacchuCount, xHacchuKingaku) Then
                Exit Function
            End If
            xParameterList.Clear()
            'SQL作成
            xSql = ""
            xSql = xSql & "UPDATE [WH_発注状況一覧2014] SET"
            xSql = xSql & " [件数] = ?"
            xSql = xSql & ",[金額] = ?"
            Call xParameterList.AddNumeric(xHacchuCount, 8, 0)      '<件数, numeric(8,0),>
            Call xParameterList.AddNumeric(xHacchuKingaku, 12, 0)   '<金額, numeric(12,0),>
            xSql = xSql & " WHERE [作成日時] = ?"
            xSql = xSql & " AND [AspitID] = ?"
            xSql = xSql & " AND [行番号] = ?"
            Call xParameterList.AddVarchar(apstrReqWorkCreateDateTime_THF100, 19)   '作成日時, varchar(19)
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                  'AspitID, nvarchar(60)
            Call xParameterList.AddNumeric(xResultTbl(0, xIdx), 4, 0)               '行番号, numeric(4, 0)
            
            Call csSQLMonitorLog("default_vbsfunction.asp", "afUpdateWork_KensuKingaku" , xSql, xParameterList)
            
            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecordCount, "afUpdateWork_KensuKingaku(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
                Set xParameterList = Nothing
                If cfSystemRetryPossible(xResultCode) Then
                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Else
                    apintDefault_ErrCd = G_CON_RESULT_CODE_NG
                End If
                Exit Function
            End Select
        End If
    Next
    Set xParameterList = Nothing
    
    afUpdateWork_KensuKingaku = True
    
End Function


Function afGetHacchuCountAndKingaku(ByVal vlngShiiresakiType, ByVal vShiiresakiHaisouCd, ByVal vHaisoPatternCd, ByRef rHacchuCount, ByRef rHacchuKingaku)
'************************************************************************
'*  関数名      : Function afGetHacchuCountAndKingaku
'*  機能概要    : 発注件数・金額を取得
'*  引数        : ByVal vlngShiiresakiType  : 仕入先 or 配送部門(IN)
'*              : ByVal vlngTuikaHaisoKubun : 通常配送 or 追加配送(IN)
'*              : ByVal vShiiresakiHaisouCd : 仕入先CD or 配送部門CD(IN)
'*              : ByVal vHaisoPatternCd     : 配送パターンCD(IN)
'*              : ByRef rHacchuCount        : 件数(OUT)
'*              : ByRef rHacchuKingaku      : 金額(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：afGetHachuInfo
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRecordCount
    Dim xResultTbl()
    
    afGetHacchuCountAndKingaku = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afGetHacchuCountAndKingaku")
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & ",ISNULL(SUM([発注金額]), 0) AS 金額"
    xSql = xSql & " FROM [H_発注F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)         '<企業CD, numeric(8,0),>
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)           '<店舗CD, numeric(4,0),>
    xSql = xSql & " AND [発注締ﾌﾗｸﾞ] = 0"
    Select Case vlngShiiresakiType
    Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
        xSql = xSql & " AND [仕入先CD] = ?"
        Call xParameterList.AddNumeric(vShiiresakiHaisouCd, 8, 0)   '<仕入先CD, numeric(8,0),>
    Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
        xSql = xSql & " AND [本部配送部門CD] = ?"
        Call xParameterList.AddNumeric(vShiiresakiHaisouCd, 8, 0)   '<本部配送部門CD, numeric(8,0),>
    End Select
    If apintReqBumonCd <> 0 Then
        xSql = xSql & " AND [部門CD] = ?"
        Call xParameterList.AddNumeric(apintReqBumonCd, 4, 0)       '<部門CD, numeric(4,0),>
    End If
    xSql = xSql & " AND [発注数量] <> 0"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    Call xParameterList.AddNumeric(vHaisoPatternCd, 4, 0)           '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
    xSql = xSql & " AND [納品日] >= ?"
    Call xParameterList.AddVarchar(apstrHachubi, 10)                '<納品日, varchar(10),> ※通常は当日、システム時刻 ≦ "04:00"は前日
    
    Call csSQLMonitorLog("default_vbsfunction.asp", "afGetHacchuCountAndKingaku" , xSql, xParameterList)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xRecordCount, xResultTbl, "afGetHacchuCountAndKingaku(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rHacchuCount    = xResultTbl(0,0)
        rHacchuKingaku  = xResultTbl(1,0)
    Case SQL_DATA_NONE
        rHacchuCount    = 0
        rHacchuKingaku  = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetHacchuCountAndKingaku = True
    
End Function


Function afGetHachuCommentUseFlg(ByVal vShiiresakiCd, ByRef rHacchuCommentUseFlg)
'************************************************************************
'*  関数名      : Function afGetHachuCommentUseFlg
'*  機能概要    : 発注コメント使用有無取得
'*  引数        : ByVal vShiiresakiCd           : 仕入先CD(IN)
'*              : ByRef rHacchuCommentUseFlg    : 発注コメント使用有無（0 or 1）(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetHachuCommentUseFlg = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afGetHachuCommentUseFlg")
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [M_取引設定] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [仕入先CD] = ?"
    xSql = xSql & " AND [発注時ｺﾒﾝﾄ使用区分] = 1"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '<企業CD, numeric(8,0),>
    Call xParameterList.AddNumeric(vShiiresakiCd, 8, 0)     '<仕入先CD, numeric(8,0),>
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetHachuCommentUseFlg(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rHacchuCommentUseFlg = 1
    Case SQL_DATA_NONE
        rHacchuCommentUseFlg = 0
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetHachuCommentUseFlg = True
    
End Function


Function afGetHacchuAndHaisouInfo(ByVal vlngShiiresakiType, ByVal vlngTuikaHaisoKubun, ByVal vShiiresakiHaisouCd, ByVal vEigyoshoChikuCd, ByVal vHaisouPatternCd, _
                                  ByVal vHaisouPatternEorC_Cd, ByVal vHaisouPatternTenpoCd, ByVal vSpecialHoliDay, ByVal vNouhinDate, ByVal vShimeTime, _
                                  ByRef rCheckHaisoPossible, ByRef rRealHacchuDate, ByRef rRequireCheck)
'************************************************************************
'*  関数名      : Function afGetHacchuAndHaisouInfo
'*  機能概要    : 配送状況＆実際発注日＆選択要否の取得
'*  引数        : ByVal vlngShiiresakiType          : 仕入先 or 配送部門(IN)
'*              : ByVal vlngTuikaHaisoKubun         : 通常配送 or 追加配送(IN)
'*              : ByVal vShiiresakiHaisouCd         : 仕入先CD or 配送部門CD(IN)
'*              : ByVal vEigyoshoChikuCd            : 営業所CD or 地区CD(IN)
'*              : ByVal vHaisouPatternCd            : 配送パターンCD(IN)
'*              : ByVal vHaisouPatternEorC_Cd       : 配送パターン営業所CD or 配送パターン地区CD(IN)
'*              : ByVal vHaisouPatternTenpoCd       : 配送パターン店舗CD(IN)
'*              : ByVal vSpecialHoliDay             : 祝祭日休業設定(IN)
'*              : ByVal vNouhinDate                 : 納品日(IN)
'*              : ByVal vShimeTime                  : 締時間(IN)
'*              : ByRef rCheckHaisoPossible         : 配送状況(OUT)
'*              : ByRef rRealHacchuDate             : 実際発注日(OUT)
'*              : ByRef rRequireCheck               : 選択のチェック要否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 旧：afSetHatchJyokyo
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'************************************************************************
    Dim xSpecialHaisoKbn    '臨時設定区分
    Dim xSpecialShimeKbn    '臨時締時間設定区分
    Dim xHacchuDateTime     '最終発注日締時間
    Dim xTempShimeDate      '比較用発注締日
    
    '---2022/01/24 【保守対応】調査用ログここから---
    If CStr(aplngLogonKigyoCd) = "8451205" And CStr(apintReqTenpoCd) = "200" And CStr(vShiiresakiHaisouCd) = "23107863" Then
        Dim xLogString
        xLogString = "vlngShiiresakiType : " & vlngShiiresakiType & vbCrLf
        xLogString = xLogString & "vlngTuikaHaisoKubun : " & vlngTuikaHaisoKubun & vbCrLf
        xLogString = xLogString & "vShiiresakiHaisouCd : " & vShiiresakiHaisouCd & vbCrLf
        xLogString = xLogString & "vEigyoshoChikuCd : " & vEigyoshoChikuCd & vbCrLf
        xLogString = xLogString & "vHaisouPatternCd : " & vHaisouPatternCd & vbCrLf
        xLogString = xLogString & "vHaisouPatternEorC_Cd : " & vHaisouPatternEorC_Cd & vbCrLf
        xLogString = xLogString & "vHaisouPatternTenpoCd : " & vHaisouPatternTenpoCd & vbCrLf
        xLogString = xLogString & "vSpecialHoliDay : " & vSpecialHoliDay & vbCrLf
        xLogString = xLogString & "vNouhinDate : " & vNouhinDate & vbCrLf
        xLogString = xLogString & "vShimeTime : " & vShimeTime
        Call csOutputLogTxt(-1, "【調査用】" & vbCrLf & xLogString, "Error", "THF100_調査用")
    End If
    '---2022/01/24 【保守対応】調査用ログここまで（下にもある）---
    
    afGetHacchuAndHaisouInfo = False
    
    rCheckHaisoPossible = ""
    rRealHacchuDate = ""
    
    Call csMonitorLog("default_vbsfunction.asp", "afGetHacchuAndHaisouInfo")
    
    '最終発注日締時間を取得
    Select Case vlngShiiresakiType
    Case P_CON_SHIIRESAKI_TYPE_SHIIRESAKI
        Select Case vlngTuikaHaisoKubun
        Case P_CON_TUIKAHAISO_KUBUN_NORMAL
            xHacchuDateTime = apObjVbs_Order.cfGetShiiresakiHacchuDateTime(aplngLogonKigyoCd, apintReqTenpoCd, vShiiresakiHaisouCd, vEigyoshoChikuCd, vHaisouPatternCd, _
                                                                           vHaisouPatternEorC_Cd, vHaisouPatternTenpoCd, vSpecialHoliDay, vNouhinDate, _
                                                                           xSpecialHaisoKbn, xSpecialShimeKbn)
        Case P_CON_TUIKAHAISO_KUBUN_ADDITIONAL
            xHacchuDateTime = apObjVbs_Order.cfGetShiiresakiHacchuDateTime_Tuika(aplngLogonKigyoCd, apintReqTenpoCd, vShiiresakiHaisouCd, vEigyoshoChikuCd, vHaisouPatternCd, _
                                                                                 vHaisouPatternEorC_Cd, vHaisouPatternTenpoCd, vSpecialHoliDay, vNouhinDate, _
                                                                                 xSpecialHaisoKbn, xSpecialShimeKbn)
        End Select
    Case P_CON_SHIIRESAKI_TYPE_HAISOUBUMON
        Select Case vlngTuikaHaisoKubun
        Case P_CON_TUIKAHAISO_KUBUN_NORMAL
            xHacchuDateTime = apObjVbs_Order.cfGetHaisobumonHacchuDateTime(aplngLogonKigyoCd, apintReqTenpoCd, vEigyoshoChikuCd, vShiiresakiHaisouCd, vHaisouPatternCd, _
                                                                           vHaisouPatternEorC_Cd, vHaisouPatternTenpoCd, vSpecialHoliDay, vNouhinDate, _
                                                                           xSpecialHaisoKbn, xSpecialShimeKbn)
        Case P_CON_TUIKAHAISO_KUBUN_ADDITIONAL
            xHacchuDateTime = apObjVbs_Order.cfGetHaisobumonHacchuDateTime_Tuika(aplngLogonKigyoCd, apintReqTenpoCd, vEigyoshoChikuCd, vShiiresakiHaisouCd, vHaisouPatternCd, _
                                                                                 vHaisouPatternEorC_Cd, vHaisouPatternTenpoCd, vSpecialHoliDay, vNouhinDate, _
                                                                                 xSpecialHaisoKbn, xSpecialShimeKbn)
        End Select
    End Select
    
    Select Case CStr(xHacchuDateTime)
    Case "-99"
        '処理エラー
        Call csWriteErrorLog("afGetHacchuAndHaisouInfo(default_vbsfunction.asp)", "処理エラー：vlngShiiresakiType=" & vlngShiiresakiType & ", vlngTuikaHaisoKubun=" & vlngTuikaHaisoKubun)
        apintDefault_ErrCd = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    Case Else
        '発注締時間(YYYY/MM/DD hh:mm) or "99:99"
    End Select
    
    '---2022/01/24 【保守対応】調査用ログここから---
    If CStr(aplngLogonKigyoCd) = "8451205" And CStr(apintReqTenpoCd) = "200" And CStr(vShiiresakiHaisouCd) = "23107863" Then
        xLogString = "xSpecialHaisoKbn : " & xSpecialHaisoKbn & vbCrLf
        xLogString = xLogString & "xSpecialShimeKbn : " & xSpecialShimeKbn & vbCrLf
        xLogString = xLogString & "vShimeTime : " & vShimeTime
        Call csOutputLogTxt(-1, "【調査用】" & vbCrLf & xLogString, "Error", "THF100_調査用")
    End If
    '---2022/01/24 【保守対応】調査用ログここまで---
    
    '判定処理
    '→配送状況の値について…"o":通常納品日、"x":通常納品日(締済)、"To":指定発注日に発注すべき納品日、"So":即受け設定納品日、"h":特殊休日、
    '                        "Ro":特殊納品日、"Rx":特殊納品日取り消し、"RTo":指定発注日に発注すべき特殊納品日
    Select Case Left(xSpecialHaisoKbn,1)
    Case "0"
        '基本設定
        If xSpecialShimeKbn = "" Then
            rCheckHaisoPossible = ""   '配送なし
        Else
            If apstrHachubiChangeTime >= vShimeTime Then
                xTempShimeDate = cfFormatDateYMD(DateAdd("d",1,Right(xSpecialHaisoKbn,10)))
            Else
                xTempShimeDate = Right(xSpecialHaisoKbn,10)
            End If
            
            '・締時間チェック
            If vShimeTime = "" Or xTempShimeDate & " " & vShimeTime <= cfSetDatetime() Then
                rCheckHaisoPossible = "x"   '通常納品日(締済)
            Else
                rRealHacchuDate = Right(xSpecialHaisoKbn,10)    '発注日の設定
                If apstrReqHatchuSoteibi = rRealHacchuDate Then
                    Select Case vlngTuikaHaisoKubun
                    Case P_CON_TUIKAHAISO_KUBUN_NORMAL
                        rCheckHaisoPossible = "To"  '指定発注日に発注すべき納品日
                        rRequireCheck = True        '選択チェックあり
                    Case P_CON_TUIKAHAISO_KUBUN_ADDITIONAL
                        rCheckHaisoPossible = "So"  '即受け設定納品日
                    End Select
                Else
                    Select Case vlngTuikaHaisoKubun
                    Case P_CON_TUIKAHAISO_KUBUN_NORMAL
                        rCheckHaisoPossible = "o"   '通常納品日
                    Case P_CON_TUIKAHAISO_KUBUN_ADDITIONAL
                        rCheckHaisoPossible = "So"  '即受け設定納品日
                    End Select
                End If
            End If
        End If
    Case "1"
        '休日設定
        rCheckHaisoPossible = "h"   '特殊休日
    Case "2"
        '臨時設定
        If apstrHachubiChangeTime >= vShimeTime Then
            xTempShimeDate = cfFormatDateYMD(DateAdd("d",1,Right(xSpecialHaisoKbn,10)))
        Else
            xTempShimeDate = Right(xSpecialHaisoKbn,10)
        End If
        
        '・締時間チェック
        If xTempShimeDate & " " & vShimeTime <= cfSetDatetime() Then
            rCheckHaisoPossible = "Rx"  '特殊納品日取り消し
        Else
            rRealHacchuDate = Right(xSpecialHaisoKbn,10)    '発注日の設定
            If apstrReqHatchuSoteibi = rRealHacchuDate Then
                rCheckHaisoPossible = "RTo" '指定発注日に発注すべき特殊納品日
                rRequireCheck = True        '選択チェックあり
            Else
                rCheckHaisoPossible = "Ro"  '特殊納品日
            End If
        End If
    End Select
    
    afGetHacchuAndHaisouInfo = True
    
End Function


Function afGetHachuCommentExists(ByVal vShiiresakiCd, ByVal vHaisouPatternCd, ByVal vNouhinDate, ByVal vlngTuikaHaisoKubun, ByRef rHachuCommentExists)
'************************************************************************
'*  関数名      : Function afGetHachuCommentExists
'*  機能概要    : 発注コメントの存在チェック取得
'*  引数        : ByVal vShiiresakiCd       : 仕入先CD(IN)
'*              : ByVal vHaisouPatternCd    : 配送パターンCD(IN)
'*              : ByVal vNouhinDate         : 納品日(IN)
'*              : ByVal vlngTuikaHaisoKubun : 通常配送 or 追加配送(IN)
'*              : ByRef rHachuCommentExists : 発注コメントデータ有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetHachuCommentExists = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afGetHachuCommentExists")
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT TOP 1 * FROM [H_発注ｺﾒﾝﾄＦ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [部門CD] = ?"
    xSql = xSql & " AND [仕入先CD] = ?"
    xSql = xSql & " AND [配送ﾊﾟﾀｰﾝCD] = ?"
    xSql = xSql & " AND [納品日] = ?"
    xSql = xSql & " AND [追加配送区分] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)     '<企業CD, numeric(8,0),>
    Call xParameterList.AddNumeric(apintReqTenpoCd, 4, 0)       '<店舗CD, numeric(4,0),>
    Call xParameterList.AddNumeric(apintReqBumonCd, 4, 0)       '<部門CD, numeric(4,0),>
    Call xParameterList.AddNumeric(vShiiresakiCd, 8, 0)         '<仕入先CD, numeric(8,0),>
    Call xParameterList.AddNumeric(vHaisouPatternCd, 4, 0)      '<配送ﾊﾟﾀｰﾝCD, numeric(4,0),>
    Call xParameterList.AddVarchar(vNouhinDate, 10)             '<納品日, varchar(10),>
    Call xParameterList.AddNumeric(vlngTuikaHaisoKubun, 1, 0)   '<追加配送区分, numeric(1,0),>
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetHachuCommentExists(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rHachuCommentExists = "有"
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetHachuCommentExists = True
    
End Function




'******
'*----- 操作ログ関連関数
'******

Sub asPutUserActionLog(ByVal vContent)
'************************************************************************
'*  関数名      : asPutUserActionLog
'*  機能概要    : 操作ログ出力
'*  引数        : vContent  :出力内容
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
    Call csPutUserActionLog("thf100",vContent)
End Sub

Sub asPutUserActionLog_Start(ByVal vTenpoCd,ByVal vBumonCd,ByVal vShiireCd,ByVal vHaisoPtn,ByVal vHattyuDay)
'************************************************************************
'*  関数名      : asPutUserActionLog_Start
'*  機能概要    : 操作ログ出力(画面起動)
'*  引数        : vTenpoCd：店舗CD
'*              : vBumonCd：部門CD
'*              : vShiireCd：仕入先CD
'*              : vHaisoPtn：配送パターンCD
'*              : vHattyuDay：発注想定日
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
    '操作ログ出力
    Call asPutUserActionLog("□発注コメント入力画面表示")
    Call asPutUserActionLog("  企業CD：" & Session("wk_ComCD"))
    Call asPutUserActionLog("  店舗CD：" & vTenpoCd)
    Call asPutUserActionLog("  部門CD：" & vBumonCd)
    Call asPutUserActionLog("  仕入先CD：" & vShiireCd)
    Call asPutUserActionLog("  配送パターンCD：" & vHaisoPtn)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
End Sub

Sub asPutUserActionLog_Search_Start(ByVal vselKensu,ByVal vHattyuDay,ByVal vhidBaseDay,ByVal vTenpoCd,ByVal vBumonCd,ByVal vKamokuCd)
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_Start
'*  機能概要    : 操作ログ出力(検索開始)
'*              : vselKensu：表示件数
'*              : vHattyuDay：発注想定日
'*              : vhidBaseDay：基点日
'*              : vTenpoCd：店舗CD
'*              : vBumonCd：部門CD
'*              : vKamokuCd：科目CD
'*  備考        : WK作成時
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 科目CDは検索で使用しないため出力しない by 吉村
'************************************************************************
    Call asPutUserActionLog("□検索処理開始")
    Call asPutUserActionLog("  表示条件：" & vselKensu)
    Call asPutUserActionLog("  発注想定日：" & vHattyuDay)
    Call asPutUserActionLog("  基点日：" & vhidBaseDay)
    Call asPutUserActionLog("  店舗CD：" & vTenpoCd)
    Call asPutUserActionLog("  部門CD：" & vBumonCd)
End Sub

Sub asPutUserActionLog_Search_End()
'************************************************************************
'*  関数名      : asPutUserActionLog_Search_End
'*  機能概要    : 操作ログ出力(検索終了)
'*  引数        : vSearchCount 検索レコード件数
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("検索処理終了")
End Sub

Sub asPutUserActionLog_Update_Start
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Start
'*  機能概要    : 操作ログ出力(更新開始)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("□更新処理開始")
End Sub

Sub asPutUserActionLog_Update(ByVal vHaisoPtn,ByVal vNouhinbi,ByVal vComment,ByVal vShinkiFlg)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update
'*  機能概要    : 操作ログ出力(更新)
'*  引数        : vHaisoPtn：配送パターンCD
'*              : vNouhinKbn：当日ﾌﾗｸﾞ
'*              : vNouhinbi：納品日
'*              : vComment：発注コメント
'*              : vShinkiFlg：新規フラグ
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
    Dim xContent

    xContent = ""
    xContent = xContent & "  配送パターンCD：" & vHaisoPtn
    xContent = xContent & "  納品日：" & vNouhinbi
    xContent = xContent & "  発注コメント：" & vComment
    select case vShinkiFlg
		case 0:
			xContent = xContent & "  (新規)"
		case 1:
			xContent = xContent & "  (更新)"
		case 2:
			xContent = xContent & "  (削除)"
	end select

    Call asPutUserActionLog(xContent)
End Sub

Sub asPutUserActionLog_Update_End(ByVal vUpdateCount)
'************************************************************************
'*  関数名      : asPutUserActionLog_Update_End
'*  機能概要    : 操作ログ出力(更新終了)
'*  引数        : vUpdateCount：更新件数
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
    Call asPutUserActionLog("  更新処理終了 [" & vUpdateCount & "件]")
End Sub

'************************************************************************
'*  関数名      : asPutUserActionLog_Update_Check
'*  機能概要    : アクションログ出力(更新前チェック)
'*  引数        : vCheckMeisho：チェック名称
'*              : vCheckResult：チェック結果("OK","NG")
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
Sub asPutUserActionLog_Update_Check(ByVal vCheckMeisho,ByVal vCheckResult)
    Call asPutUserActionLog("  [更新前チェック]：" & vCheckMeisho & " " & vCheckResult)
End Sub
%>

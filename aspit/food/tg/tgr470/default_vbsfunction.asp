<!-- default_vbsfunction.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************


Sub asGetParameters_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asGetParameters_MeisaiSearch()
'*  機能概要    : パラメータ取得処理処理
'*  引数        : 無し
'*  備考        : Rev 23.8.18でmeisai_ajax_search.aspから移動
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim objBASP
    
    Call csMonitorLog("default_vbsfunction.asp", "asGetParameters_MeisaiSearch")
    
    agstrLogName  = cfRequestToCStr("strLogName")
    apstrLogName  = cfRequestToCStr("strLogName")
    
    '--------------------------------------------------------
    ' 検索時条件
    '--------------------------------------------------------
    '対象期間
    apintRdoKikan = cfRequestToCInt("hidrdoKikan",0)
    Select Case apintRdoKikan
    Case P_CON_KIKAN_GATSUDO
        '月度
        apstrGatsudo = cfRequestToCStr("hidselYearF") & "/" & cfRequestToCStr("hidselMonthF")
    Case P_CON_KIKAN_DATE_RANGE
        '日付範囲
        apstrZenTanaDate = cfRequestToCStr("hidselYearF") & "/" & cfRequestToCStr("hidselMonthF") & "/" & cfRequestToCStr("hidselDayF")
        apstrKonTanaDate = cfRequestToCStr("hidselYearT") & "/" & cfRequestToCStr("hidselMonthT") & "/" & cfRequestToCStr("hidselDayT")
    End Select
    
    '企業・店舗
    aplngSelKigyo        = cfRequestToCLng("hidSelKigyo",0)                     '選択企業CD
    apstrSelTenpo        = cfRequestToCStr("hidSelTenpo")                       '選択店舗INDEXのカンマ区切り文字列
    apstrArrTenpo        = Split(apstrSelTenpo, ",")                            '選択店舗INDEX配列
    
    '仕入先・大分類・中分類・食材コード・食材名称
    aplngSelShiire       = cfRequestToCLng("hidSelSiire",0)                     '選択仕入先CD
    aplngSelDaibunrui    = Cint(right(cfRequestToCStr("hidSelDaibunrui"),4))    '選択大分類CD
    aplngSelChubunrui    = Cint(right(cfRequestToCStr("hidSelChubunrui"),4))    '選択中分類CD
    apintRdoShokuzai     = cfRequestToCInt("hidrdoShokuzai",0)                  '食材(0:値指定, 1:複数指定, 2:前方一致, 3:範囲指定)
    aplngShokuzaiCdF     = cfRequestToCStr("hidShokuzaiCdF")                    '食材コードFROM
    aplngShokuzaiCdT     = cfRequestToCStr("hidShokuzaiCdT")                    '食材コードTO
On Error Resume Next
    Set objBASP  = Server.CreateObject("BASP21")
    aplngShokuzaiNm      = cfRequestToCStrWithBASP("hidShokuzaiNm", objBASP)    '食材名称
    Set objBASP  = Nothing
On Error GoTo 0
    
    '絞込条件・出力条件・出力明細・表示順
    apblnShowOnlyNotInput    = (cfRequestToCInt("blnShowOnlyNotInput", 0) = 1)  '絞込条件（今回棚卸未入力の食材のみ表示）
    apblnShowOnlyInputted    = (cfRequestToCInt("blnShowOnlyInputted", 0) = 1)  '絞込条件（今回未入力の食材を含まない）
    apblnShowOnlyNumMinus    = (cfRequestToCInt("blnShowOnlyNumMinus", 0) = 1)  '絞込条件（使用数量がマイナスの食材のみ表示）
    apblnShowOnlyDiffTanka   = (cfRequestToCInt("blnShowOnlyDiffTanka", 0) = 1) '絞込条件（前回単価と今回単価の差が？？％より大きい食材のみ表示）
    apintNotInputDisplay     = cfRequestToCInt("hidrdoNotInputDisplay", 1)      '絞込条件（未入力の食材を 1:未入力として表示, 2:理論値で表示）
    apintDiffRate            = cfRequestToCInt("intDiffRate", 0)                '絞込条件（単価差の基準パーセンテージ）
    apblnChkHaiki            = (cfRequestToCInt("hidchkHaiki", 0) = 1)          '出力条件（入出庫数量から廃棄数量を差し引く）
    apblnOutputBumon         = (cfRequestToCInt("blnOutputBumon", 0) = 1)       '出力明細（部門計を出力）
    apblnOutputDaiBunrui     = (cfRequestToCInt("blnOutputDaiBunrui", 0) = 1)   '出力明細（大分類計を出力）
    apblnOutputChuBunrui     = (cfRequestToCInt("blnOutputChuBunrui", 0) = 1)   '出力明細（中分類計を出力）
    apblnOutputMeisai        = (cfRequestToCInt("blnOutputMeisai", 0) = 1)      '出力明細（食材明細を出力）
    apintRdoOrder            = cfRequestToCInt("hidrdoOrder", 0)                '表示順(0:食材コード, 1:使用量(金額), 2:回転数, 3:今回棚卸金額, 4:今回単価)
    apintDirection           = cfRequestToCInt("hidrdoDirection", 0)            '表示順(1:昇順, 2:降順)
    If Not apblnOutputDaiBunrui Then
        apblnOutputChuBunrui = False
    End If
    
    '--------------------------------------------------------
    ' 処理判断フラグ関連
    '--------------------------------------------------------
    apintDispMode         = cfRequestToCInt("hidDispMode",0)         '表示モード【1:明細表示 2:プレビュー】
    apintWkCreate         = cfRequestToCInt("hidwkCreateFlg",0)      'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
    apintAddJyoken        = cfRequestToCInt("hidAddJyokenTenpo",0)   '検索条件追加(店舗CD)【0:追加しない/1:追加する】
    apintBumonMode        = cfRequestToCInt("hidBumonMode",0)        '検索条件追加(部門CD)【0:追加しない/1:追加する】
    
    '--------------------------------------------------------
    ' 明細画面からのパラメータ
    '--------------------------------------------------------
    apstrSelectSysDate    = cfRequestToCStr("hidwkCreateDate")       'Wk作成日付
    apstrSelectTenpoCd    = cfRequestToCStr("hidsearchTenpoCd")      '検索対象店舗CD(明細HTML表示時のみ)
    apstrSelectBumonCd    = cfRequestToCStr("hidsearchBumonCd")      '検索対象部門CD(明細HTML表示時のみ)
    
    If apstrSelectSysDate <> "" Then
        '引継時は引継日付を入れる
        apstrSysDate = apstrSelectSysDate
    End If
    
    apintFcMode   = cfRequestToCInt("intFcMode", G_CON_FC_MODE_NORMAL) '0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
    apintTenpoKbn = cfRequestToCInt("hidTenpoKbn",0)                   '0:店舗ログイン,1:本部ログイン
    If (apstrSelTenpo = "0") Or apintTenpoKbn = 0 Then
        '店舗選択なしまたは店舗ログインの場合は基点日は条件に入れない（閉店店舗も表示できるように）
        apstrKitenDay = ""
    Else
        apstrKitenDay = cfRequestToCStr("hidKitenDay")
    End If
    
End Sub


Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名      : Function afSetOutputKigyoTenpo()
'*  機能概要    : 出力対象企業/店舗の設定
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : Rev 23.8.18でmeisai_ajax_search.aspから移動
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xSelectListCnt
    Dim xSelectListTbl()
    Dim xIndex
    Dim xIdx
    
    afSetOutputKigyoTenpo = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afSetOutputKigyoTenpo")
    
    Set xParameterList = New ParameterList
    
    '決算月・決算日を抽出
    xSql = ""
    xSql = xSql & "SELECT WK_選択店舗.企業CD"
    xSql = xSql & "     , WK_選択店舗.店舗CD"
    xSql = xSql & "     , M_企業.決算月"
    xSql = xSql & "     , M_企業.決算日"
    xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
    xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
    xSql = xSql & "  FROM M_企業"
    xSql = xSql & "  INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD "
    '店舗絞り込みSQL
    xSql = xSql & " INNER JOIN ("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, P_CON_TENPO_ALL, apstrKitenDay, aplngSelKigyo, apstrSelTenpo, xParameterList)
    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    xSql = xSql & " GROUP BY WK_選択店舗.企業CD,WK_選択店舗.店舗CD,M_企業.決算月, M_企業.決算日, M_企業.年度ﾌﾗｸﾞ, M_企業.月度ﾌﾗｸﾞ "
    xSql = xSql & " ORDER BY WK_選択店舗.企業CD"
    
    
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, xSelectListTbl, "afSetOutputKigyoTenpo(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    
    
    If (apintResult = SQL_SUCCESS) Then
        '取得データを企業別に分類しながら配列にセット
        apintKigyoCdLoopCnt = 0
        Redim aparrKigyoLoopDataTbl_Flg(xSelectListCnt - 1, 3)
        For xIdx = 0 To (xSelectListCnt - 1)
            If xIdx = 0 Then
                '初回時、データセット
                ReDim aparrKigyoLoopDataTbl(0)
                ReDim aparrTenpoLoopDataTbl(0)
                
                
                apintKigyoCdLoopCnt = 1
                aparrKigyoLoopDataTbl(0) = Trim(CStr(xSelectListTbl(0, 0)))
                aparrTenpoLoopDataTbl(0) = Trim(CStr(xSelectListTbl(1, 0)))
                
                aparrKigyoLoopDataTbl_Flg(0,0) = Trim(CStr(xSelectListTbl(2, 0))) '決算月
                aparrKigyoLoopDataTbl_Flg(0,1) = Trim(CStr(xSelectListTbl(3, 0))) '決算日
                aparrKigyoLoopDataTbl_Flg(0,2) = Trim(CStr(xSelectListTbl(4, 0))) '年度ﾌﾗｸﾞ
                aparrKigyoLoopDataTbl_Flg(0,3) = Trim(CStr(xSelectListTbl(5, 0))) '月度ﾌﾗｸﾞ
                
            Else
                '２回目以降、企業ブレイクを監視
                If Trim(CStr(xSelectListTbl(0, xIdx - 1))) <> Trim(CStr(xSelectListTbl(0, xIdx))) Then
                    '企業か業態のブレイク時、新たな配列を確保
                    ReDim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
                    ReDim Preserve aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt)
                    
                    aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xSelectListTbl(0, xIdx)))
                    aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xSelectListTbl(1, xIdx)))
                    
                    aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,0) = Trim(CStr(xSelectListTbl(2, xIdx)))
                    aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,1) = Trim(CStr(xSelectListTbl(3, xIdx)))
                    aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,2) = Trim(CStr(xSelectListTbl(4, xIdx)))
                    aparrKigyoLoopDataTbl_Flg(apintKigyoCdLoopCnt,3) = Trim(CStr(xSelectListTbl(5, xIdx)))
                    
                    apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
                Else
                    '同一企業の場合、店舗CDを追加
                    aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xSelectListTbl(1, xIdx)))
                End If
            End If
        Next
        afSetOutputKigyoTenpo = True
    End If
    
End Function


Function afGetZaikoCtlM(pKigyoCd)
'************************************************************************
'*  関数名      : Function afGetZaikoCtlM
'*  機能概要    : 在庫コントロールマスタからデータを取得する
'*  引数        : pKigyoCd:企業コード
'*  戻り値      : True:成功 False:失敗
'*  備考        : Rev 23.8.18でmeisai_ajax_search.aspから移動
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 19.10.30 No.19_037 棚卸変換倍率の計算式変更(s-957) by 力久 
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************
Dim xSql
Dim xSelectListCnt
Dim xSelectList()

Dim xParameterList

    afGetZaikoCtlM = False
    
    Call csMonitorLog("default_vbsfunction.asp", "afGetZaikoCtlM")
    
    'SQL作成
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 単価単位使用区分"
    xSql = xSql & ",経費科目在庫計上区分"
    xSql = xSql & ",単価計算区分"
    xSql = xSql & ",単価計算区分2"
    xSql = xSql & ",締年月"
    xSql = xSql & ",単価計算区分詳細"
    xSql = xSql & ",発注単位使用区分"
    xSql = xSql & ",調理単位使用区分"
    xSql = xSql & ",単価計算区分_半製品"
    xSql = xSql & ",税込食材単価金額表示区分"
    xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(pKigyoCd, 8, 0)
    xSql = xSql & " AND ﾃﾞｰﾀ移行済ﾌﾗｸﾞ = 1 "
    
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, xSelectList, "afGetZaikoCtlM(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    
    If (apintResult = SQL_SUCCESS) Then
        apintTankaTani              = Cint(xSelectList(0,0))    '単価単位使用区分(1:使用、2:使用(棚卸単位優先))
        apintKeihiKbn               = Cint(xSelectList(1,0))    '経費科目在庫計上区分(0:計上しない、1:計上する)
        apintTankaCalcKbn           = Cint(xSelectList(2,0))    '単価計算区分(0:最終仕入単価、1:月別総平均単価 2:マスタ単価)
        apintTankaCalcKbn_2         = Cint(xSelectList(3,0))    '単価計算区分2(0:部門単位、1:店舗単位)
        apstrShimeYM                = CStr(xSelectList(4,0))    '締年月
        apintTankaCalcKbn_Detail    = Cint(xSelectList(5,0))    '単価計算区分詳細(0:設定無し 1～12:引継期間)
        aplngHacchuTaniUseKubun     = CLng(xSelectList(6,0))    '発注単位使用区分(0:使用しない、1:使用する)
        aplngCookTaniUseKubun       = CLng(xSelectList(7,0))    '調理単位使用区分(0:使用しない、1:使用する)
        apintTankaCalcKbn_Hanseihin = CLng(xSelectList(8,0))    '単価計算区分_半製品(1:食材の設定に準拠する、2:マスタ単価)
        apintTaxIncludedDisplay     = Cint(xSelectList(9,0))    '税込食材単価金額表示区分(1:税込のまま表示 2:税抜にして表示)
        
        afGetZaikoCtlM = True
    End If
    
End Function

%>
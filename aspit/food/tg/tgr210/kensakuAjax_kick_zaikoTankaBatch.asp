
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--include_ajax.aspファイルはRev 23.8.18で追加したインクルードファイル(include_ajax_shokuzai_kick_zaikoTankaBatch等)にまとめました-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_kick_zaikoTankaBatch.asp
'*  機能概要    : 在庫単価計算共通バッチを実行する。待ち合わせも担う。
'*  備考        : 以下の流れで処理する。
'*              : 【バッチ実行時】
'*              : 　①W_在庫単価計算対象 に登録
'*              : 　②W_バッチ実行経過 に登録
'*              : 　③在庫単価計算共通バッチ を実行
'*              : 【バッチ待ち合わせ時】
'*              : 　①W_バッチ実行経過 の処理ステータスを取得
'*              : 　②処理ステータスを返却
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
    apstrLogName                     = apRequestDataMap.GetStr("strLogName")
    apstrExeKickDateTime             = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())
    apstrSourceId                    = apRequestDataMap.GetStr("strSourceId")
    apintFcMode                      = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apstrKitenDay                    = apRequestDataMap.GetStr("idSelect_Common_KitenDay")

    apstrdateTanaoroshiDate          = cfIIf( apRequestDataMap.GetStr("selTanaoroshiDate") <> "0" , apRequestDataMap.GetStr("selTanaoroshiDate") , apRequestDataMap.GetStr("dateTanaoroshiDate") )
    apintHyojijun                    = apRequestDataMap.GetInt("hidHyojijun", apRequestDataMap.GetInt("intHyojijun", P_CON_HYOJIJUN_SHOKUZAI_CODE))
    apintShuturyokuTanni             = apRequestDataMap.GetInt("hidShuturyokuTanni", apRequestDataMap.GetInt("intShuturyokuTanni", P_CON_SHUTURYOKU_TANNI_KIGYO))
    aplngKigyoCd                     = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpoCd                     = apRequestDataMap.GetInt("intTenpo", apintLogonTenpoCd)
    apintBumonCd                     = apRequestDataMap.GetLng("intBumon", 0)
    apstrHacchuBunrui                = apRequestDataMap.GetStr("lngHacchuBunrui")
    apintDaiBunrui                   = apRequestDataMap.GetInt("intDaiBunrui", 0)
    apintChuBunrui                   = apRequestDataMap.GetInt("intChuBunrui", 0)
    
    apintBumonListExistFlg           = apRequestDataMap.GetInt("hidBumonListExistFlg",0)
    apintJittanaHyojiKubun           = apRequestDataMap.GetInt("intJittanaHyojiKubun", P_CON_JITTANA_HYOJI_KUBUN_NO)
    apintJittanaMinyuryokuHyojiKubun = apRequestDataMap.GetInt("hidJittanaMinyuryokuHyojiKubun", apRequestDataMap.GetInt("intJittanaMinyuryokuHyojiKubun", P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO))
    
    aplngMeisaiSelListCnt            = apRequestDataMap.GetLng("hidlngMeisaiSelListCnt",0)

    If( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_KIGYO )Then
        aplngMeisaiSelCd             = apRequestDataMap.GetStrNullToDefault("lngKigyo_meisai", "")
    Else
        If( apintBumonListExistFlg = 1 AND apstrSourceId = "lngBumon_meisai")Then
            aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngBumon_meisai", "")
        Else
            aplngMeisaiSelCd         = apRequestDataMap.GetStrNullToDefault("lngTenpo_meisai", "")
        End If
    End If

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
    '・引継パラメータ
    Dim xblnIsKick     'true：バッチ実行、false：待ち合わせ

    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xblnIsKick         = apRequestDataMap.GetBool("blnIsKick")
    
    If xblnIsKick Then
        'バッチ実行
   
        '操作監視履歴(開始)
        If PG_KANSHI="ON" Then
            Call cfSrchWriteLog_Param(Left(apstrExeKickDateTime, 19))
        End If

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------
        If Not afInsertWork_ZaikoTankaBatch() Then
            Exit Sub
        End If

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
        
        '操作監視履歴(終了)
        '・明細表示終了時 or 帳票表示終了時 にて実施するのでスキップ
        'If PG_KANSHI="ON" Then
        '   Call cfSrchWriteEndLog_Param(Left(apstrExeKickDateTime, 19))
        'End If

        apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
    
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


Function afInsertWork_ZaikoTankaBatch()
'************************************************************************
'*  関数名      : Function afInsertWork_ZaikoTankaBatch
'*  機能概要    : 検索結果を[W_在庫単価計算対象]に登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★処理のおおまかな流れは、afInsertWork_MeisaiSearch() と同じ。（登録先ワークが異なる）
'*              : ★登録対象となる企業食材に afInsertWork_MeisaiSearch() と差異が無いようにすること。
'*              : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xIdx
    
    '--企業毎にセットする値--
    Dim xWorkCreateConfigCnt
    Dim xWorkCreateConfigTbl()
    '企業関連情報
    Dim xTempKigyoCd         '企業CD
    Dim xTempKessanDay       '決算日
    Dim xTempGatsudoFlg      '月度フラグ
    '在庫関連情報
    Dim xTempTankaCalcKubun           '単価計算区分
    Dim xTempTankaCalcKubun2          '単価計算区分2
    Dim xTempRironchiUseFlg           '棚卸理論値使用区分
    Dim xTempShimeYM                  '締年月
    Dim xTempKeihiCheckKubun          '経費科目在庫計上区分
    Dim xTempGetumatuTanaoroshiKubun  '月末棚卸区分
    Dim xTempTankaCalcKubunHanseihin  '単価計算区分_半製品
    Dim xTempHacchuBunruiUseDateFrom  '発注分類使用期間(From)
    Dim xTempHacchuBunruiUseDateTo    '発注分類使用期間(To)
    '発注関連情報
    Dim xTempBumonHacchuBunruiControlFlg   '部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
    
    Dim xintRironchiInsertFlg         '理論値データをINSERTするかどうかのﾌﾗｸﾞ
    Dim xintKigyoGetumatuFlg          '各企業における、その日が企業にとっての月末かどうかの判断ﾌﾗｸﾞ

    afInsertWork_ZaikoTankaBatch = False
    

    '①[M_企業]・[M_在庫ｺﾝﾄﾛｰﾙ]・[M_発注ｺﾝﾄﾛｰﾙ]のデータ取得
    If Not afGet_KigyoZaikoData(xWorkCreateConfigCnt, xWorkCreateConfigTbl) Then
        Exit Function
    End If
    
    '②．①の取得企業ごとに食材単位の棚卸情報をワークに登録する。（企業単位でループ）
    For xIdx = 0 to xWorkCreateConfigCnt - 1
        
        '理論値INSERTﾌﾗｸﾞ・月末日指定ﾌﾗｸﾞを初期化
        xintRironchiInsertFlg = 0
        xintKigyoGetumatuFlg  = 0
        
        xTempKigyoCd                     = cfTryCLng(xWorkCreateConfigTbl(0,xIdx),0)
        xTempKessanDay                   = cfTryCLng(xWorkCreateConfigTbl(1,xIdx),99)
        xTempGatsudoFlg                  = cfTryCLng(xWorkCreateConfigTbl(2,xIdx),0)
        xTempShimeYM                     = cfTryCStr(xWorkCreateConfigTbl(3,xIdx))
        xTempTankaCalcKubun              = cfTryCLng(xWorkCreateConfigTbl(4,xIdx),P_CON_TANKA_CALC_LAST_SHIIRE)
        xTempTankaCalcKubun2             = cfTryCLng(xWorkCreateConfigTbl(5,xIdx),P_CON_TANKA_CALC2_TENPO_TANNI)
        xTempRironchiUseFlg              = cfTryCLng(xWorkCreateConfigTbl(6,xIdx),0)
        xTempKeihiCheckKubun             = cfTryCLng(xWorkCreateConfigTbl(7,xIdx),0)
        xTempGetumatuTanaoroshiKubun     = cfTryCLng(xWorkCreateConfigTbl(8,xIdx),0)
        xTempTankaCalcKubunHanseihin     = cfTryCLng(xWorkCreateConfigTbl(9,xIdx),P_CON_TANKA_CALC_KUBUN_HAN_NORMAL)
        xTempBumonHacchuBunruiControlFlg = cfTryCLng(xWorkCreateConfigTbl(10,xIdx),0)
        
        ' 単価計算区分＝月別総平均 or 先入先出法 の企業が対象
        If xTempTankaCalcKubun = P_CON_TANKA_CALC_ALL_AVERAGE OR xTempTankaCalcKubun = P_CON_TANKA_CALC_FIRST_IO Then


            ' TODO : ワーク登録に必要な各種値の取得


            ' TODO : 棚卸実施済みデータの取得
            'If Not afGetSVGTanaoroshiItiranhyo2014_Jittana()
            '    Exit Function
            'End If

            ' TODO : 以下以外の場合の企業が対象
            ' TODO : ・ループ企業.月末棚卸を実施する(月末棚卸区分 <> 0) かつ 棚卸実施日がループ企業.月末日と一致
            ' TODO : ・②－１でデータ有り かつ 検索部．実棚未入力食材区分＝1（理論値で表示） かつ ループ企業．棚卸理論値表示区分＝1(理論値使用する） 
            'If True Then

                ' TODO : 棚卸未実施データを登録
                'If Not afCreateWZaikoTankaCalculateTarget_Rironchi()
                '    Exit Function
                'End If

            'End If
        End If
    Next
    
    afInsertWork_ZaikoTankaBatch = True
    
End Function


Function afGetSVGTanaoroshiItiranhyo2014_Jittana(  vKigyoCd,vstrJoinSql _
                                                     ,vstrItemKigyoCD_L _
                                                     ,vstrItemKigyoNM_L _
                                                     ,vstrItemKigyoDisp_R _
                                                     ,vstrItemTenpoNM _
                                                     ,vChukanBunruiTanaoroshiUseFlg _
                                                     ,vTempBumonHacchuBunruiControlFlg _
                                                     ,vstrHacchuBunruiUseDateFrom _
                                                     ,vstrHacchuBunruiUseDateTo _
                                                     ,vintJittanaRecordCnt)
'************************************************************************
'*  関数名      : Function afGetSVGTanaoroshiItiranhyo2014_Jittana
'*  機能概要    : SVG_棚卸一覧表2015へ登録予定の棚卸実施済みデータを取得
'*  引数        : vintKigyoCd                      : ループ企業CD
'*              : vstrJoinSql                      : 帳票表示設定 JOIN句SQL
'*              : vstrItemKigyoCD_L                : 企業CDLの項目
'*              : vstrItemKigyoNM_L                : 企業名称Lの項目
'*              : vstrItemKigyoDisp_R              : 企業Rの項目
'*              : vstrItemTenpoNM                  : 店舗名称の項目
'*              : vChukanBunruiTanaoroshiUseFlg    : 中間分類棚卸使用フラグ
'*              : vTempBumonHacchuBunruiControlFlg : 部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
'*              : vstrHacchuBunruiUseDateFrom      : 発注分類使用期間開始日
'*              : vstrHacchuBunruiUseDateTo        : 発注分類使用期間終了日
'*              : vintJittanaRecordCnt             : レコード件数
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afCreateSVGTanaoroshiItiranhyo2014_Jittana
'*              : ★ 取得結果がコピー元のワーク登録対象と差異がないこと！！
'*              : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xIdx
Dim xObjArgument
Dim xResultCode
Dim xintTenpoCd
Dim xTempCount  'SQL処理件数の一時退避用

afGetSVGTanaoroshiItiranhyo2014_Jittana = False
    
' TODO:後で

afGetSVGTanaoroshiItiranhyo2014_Jittana = True

End Function


Function afCreateWZaikoTankaCalculateTarget_Rironchi(vKigyoCd _
                                                   , vstrJoinSql _
                                                   , vstrItemKigyoCD_L _
                                                   , vstrItemKigyoNM_L _
                                                   , vstrItemKigyoDisp_R _
                                                   , vstrItemTenpoNM _
                                                   , vintDateDiff_JisshiGatudo_ShimeGatudo _
                                                   , vStrShimeYMD _
                                                   , vTempKeihiCheckKubun _
                                                   , vTanaoroshiJisshiGatsudo _
                                                   , vStrRironchiTanaoroshiTanka _
                                                   , vTempTankaCalcKubun _
                                                   , vTempBumonHacchuBunruiControlFlg _
                                                   , vstrHacchuBunruiUseDateFrom _
                                                   , vstrHacchuBunruiUseDateTo _
                                                   , vintKigyoGetumatuFlg _
                                                   , vstrHanseihinKubun)
'************************************************************************
'*  関数名      : Function afCreateWZaikoTankaCalculateTarget_Rironchi
'*  機能概要    : W_在庫単価計算対象へ、棚卸未実施データを登録
'*  引数        : vintKigyoCd                           : ループ企業CD
'*              : vstrJoinSql                           : 帳票表示設定 JOIN句SQL
'*              : vstrItemKigyoCD_L                     : 企業CDLの項目
'*              : vstrItemKigyoNM_L                     : 企業名称Lの項目
'*              : vstrItemKigyoDisp_R                   : 企業Rの項目
'*              : vstrItemTenpoNM                       : 店舗名称の項目
'*              : vintDateDiff_JisshiGatudo_ShimeGatudo : 棚卸実施月度と締年月度の差(棚卸実施月度-締月度)
'*              : vStrShimeYMD                          : 在庫の締年月日
'*              : vTempKeihiCheckKubun                  : 経費科目在庫計上区分
'*              : vTanaoroshiJisshiGatsudo              : 棚卸実施日の月度(どの在庫テーブルを見るかを判断する際に使用)
'*              : vStrRironchiTanaoroshiTanka           : 理論値の場合に使用する棚卸単価の項目名
'*              : vTempTankaCalcKubun                   : 理論値の場合に使用する棚卸単価の区分(P_CON_TANKA_CALC_LAST_SHIIRE , P_CON_TANKA_CALC_ALL_AVERAGE , P_CON_TANKA_CALC_MASTER)
'*              : vTempBumonHacchuBunruiControlFlg      : 部門ごとに発注分類表示を制御するかどうかのﾌﾗｸﾞ
'*              : vstrHacchuBunruiUseDateFrom           : 発注分類使用期間開始日
'*              : vstrHacchuBunruiUseDateTo             : 発注分類使用期間終了日
'*              : vintKigyoGetumatuFlg                  : 指定した棚卸実施日がその企業にとっての月末であるかどうかの判断ﾌﾗｸﾞ
'*              : vstrHanseihinKubun                    : 登録対象の半製品区分（空欄：一括、"0"：通常食材、"1"：半製品）
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afCreateSVGTanaoroshiItiranhyo2014_Rironchi
'*              : ★ ワークへの登録対象がコピー元と差異がないこと！！
'*              : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xIdx
Dim xObjArgument
Dim xResultCode
Dim xFromDate
Dim xintTenpoCd

afCreateWZaikoTankaCalculateTarget_Rironchi = False
    
    ' TODO: 後で

afCreateWZaikoTankaCalculateTarget_Rironchi = True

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
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWBatchExecutionProgress(kensakuAjax_kick_zaikoTankaBatch.asp)")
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
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShoriStatus(kensakuAjax_kick_zaikoTankaBatch.asp)")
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
        Call csWriteDebugLog("afKickZaikoTankaBatch(kensakuAjax_kick_zaikoTankaBatch.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afKickZaikoTankaBatch(kensakuAjax_kick_zaikoTankaBatch.asp)", "バッチ起動エラー:" & err.Description)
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
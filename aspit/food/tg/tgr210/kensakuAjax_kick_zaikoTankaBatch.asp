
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
'*  備考        : ★ コピー元：afInsertWork_MeisaiSearch
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[W_在庫単価計算対象]
'*              :    ・ワーク登録対象 ：棚卸未実施データ
'*              :                     ：M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分 が 月別総平均単価 or 先入先出法 の企業
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xArray
    Dim xIdx
    Dim xTemp

    Dim xWorkCreateConfigCnt
    Dim xWorkCreateConfigTbl()
    
    '--帳票設定 保持変数--
    Dim xstrJoinSql           '帳票表示設定情報取得用の結合SQL
    Dim xstrItemKigyoCD_L     '表示項目名_企業LCD
    Dim xstrItemKigyoNM_L     '表示項目名_企業L名称
    Dim xstrItemKigyoDisp_R   '表示項目名_企業R
    Dim xstrItemTenpoNM       '表示項目名_店舗名称

    '--企業毎にセットする値--
    '企業関連情報
    Dim xTempKigyoCd         '企業CD
    Dim xTempKessanDay       '決算日
    Dim xTempGatsudoFlg      '月度フラグ
    Dim xTempKitenDay        '基点日
    Dim xTempEndDay          '月度終了日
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
    
    Dim xintJittanaRecordCnt          '実棚件数(理論値データをINSERTするかどうかの判断で使用)
    Dim xStrTanaoroshiGetumatuYMD     '棚卸日の年月度における月末日
    Dim xintRironchiInsertFlg         '理論値データをINSERTするかどうかのﾌﾗｸﾞ
    Dim xintKigyoGetumatuFlg          '各企業における、その日が企業にとっての月末かどうかの判断ﾌﾗｸﾞ
    
    '理論値で使用する項目
    Dim xStrShimeYMD         '締年月の年月日(締年月To)
    Dim xStrStartDay         '締年月From
    Dim xStrRironchiTanaoroshiTanka  '理論値の場合に使用する棚卸単価の項目名
    
    Dim xTanaoroshiJisshiGatsudo              '棚卸実施日の月度(どの在庫テーブルを見るかを判断する際に使用)
    Dim xintDateDiff_JisshiGatudo_ShimeGatudo '棚卸実施日の月度と締年月の差をintで格納
    Dim xZaikoRirekiTblUseFlg                 'G_在庫履歴Fを見るかどうかの判断ﾌﾗｸﾞ
    Dim xChukanBunruiTanaoroshiUseFlg         '中間分類棚卸使用フラグ
    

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
        
        ' ★コピー元差分★ 単価計算区分＝月別総平均単価 or 先入先出法 の企業が対象
        If xTempTankaCalcKubun = P_CON_TANKA_CALC_ALL_AVERAGE OR xTempTankaCalcKubun = P_CON_TANKA_CALC_FIRST_IO Then

            '発注分類使用期間を取得
            '(期間開始日：在庫締年月の月度開始日/ 期間終了日：在庫期間終了日（在庫締年月の翌々月度末日）)
            Call csGetGetudoDate(xTempShimeYM, xTempKessanDay, xTempGatsudoFlg, xTempHacchuBunruiUseDateFrom, xTemp)
            Call csGetGetudoDate(Left(cfFormatDateYMD(DateAdd("m", 2, xTempShimeYM & "/01")), 7), xTempKessanDay, xTempGatsudoFlg, xTemp, xTempHacchuBunruiUseDateTo)

            'ループ企業の帳票表示設定を取得
            If Not cfGetRptDispConf(aplngLogonKigyoCd, apintLogonTenpoCd, Session("Wk_ComType"), "G_棚卸F", "企業CD", "店舗CD" _
                                  , xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
                                  , xstrItemTenpoNM, False) Then
                apintResultCode = G_CON_RESULT_CODE_NG
                Exit Function
            End If
        
        '②－２．指定棚卸実施日の月度を取得し、在庫基本マスタ情報から必要な情報をセットする。

            'a）棚卸実施日の月度を取得(csGetGetudo（検索部．棚卸実施日、　①．決算日、　①．月度ﾌﾗｸﾞ）)
            Call csGetGetudo(apstrdateTanaoroshiDate,xTempKessanDay,xTempGatsudoFlg,xTanaoroshiJisshiGatsudo)

            '---（月末日判断）未実施データをワークに登録するかどうか判断するﾌﾗｸﾞを設定---
            If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES AND xTempRironchiUseFlg = 1 )Then
                '棚卸実施日が、その企業にとっての月末であるかの判断
                Call csGetGetudoDate(xTanaoroshiJisshiGatsudo, xTempKessanDay, xTempGatsudoFlg, xStrStartDay , xStrTanaoroshiGetumatuYMD)

                '該当の企業が「月末棚卸を実施する(月末棚卸区分<>0) かつ 指定日がその企業にとっての月末日」 だった場合、実棚データ無しでも、理論値データINSERT
                If xTempGetumatuTanaoroshiKubun <> 0 AND Right(apstrdateTanaoroshiDate,2) = Right(xStrTanaoroshiGetumatuYMD,2) Then
                    xintRironchiInsertFlg = 1
                    xintKigyoGetumatuFlg = 1
                End If
            End If
            
            'b）上記月度と締年月の差から、どの在庫テーブルを参照するか判断(G_在庫F or G_在庫履歴F())
            'c）単価計算区分から、在庫Fのどの項目を参照するか判断
            xintDateDiff_JisshiGatudo_ShimeGatudo = DateDiff("m",xTempShimeYM,xTanaoroshiJisshiGatsudo)
            If( xintDateDiff_JisshiGatudo_ShimeGatudo <= 0  )Then
                xZaikoRirekiTblUseFlg = 1   'G_在庫履歴Fを使用
                xStrRironchiTanaoroshiTanka = " 当月末棚卸単価 "

            'd) 決算日、月度フラグから、[[指定棚卸実施日月度]]の前月最終日を算出
                Call csGetGetudoDate(Left(CStr(DateAdd("m","-1",xTanaoroshiJisshiGatsudo)),7), xTempKessanDay, xTempGatsudoFlg, xStrStartDay , xStrShimeYMD)
            Else
                xZaikoRirekiTblUseFlg = 0   'G_在庫Fを使用
                If( xintDateDiff_JisshiGatudo_ShimeGatudo <= 1 )Then
                    Select Case xTempTankaCalcKubun
                    Case P_CON_TANKA_CALC_LAST_SHIIRE , P_CON_TANKA_CALC_ALL_AVERAGE
                        xStrRironchiTanaoroshiTanka = "VG_在庫評価単価_当月.単価"
                    Case Else
                        xStrRironchiTanaoroshiTanka = ""
                    End Select
                Else
                    Select Case xTempTankaCalcKubun
                    Case P_CON_TANKA_CALC_LAST_SHIIRE , P_CON_TANKA_CALC_ALL_AVERAGE
                        xStrRironchiTanaoroshiTanka = "VG_在庫評価単価_翌月.単価"
                    Case Else
                        xStrRironchiTanaoroshiTanka = ""
                    End Select
                    
                    '棚卸実施日の月度 > 締年月 + 1ヶ月 (締年月の翌々月以降)だった場合、棚卸実施日の月度 ＝ 棚卸実施日の月度 － 1ヶ月 をセット
                    xTanaoroshiJisshiGatsudo = Left(CStr(DateAdd("m",-1,xTanaoroshiJisshiGatsudo)),7)
                End If
            
            'd) 決算日、月度フラグから、締年月の年月日を算出
                Call csGetGetudoDate(xTempShimeYM, xTempKessanDay, xTempGatsudoFlg, xStrStartDay , xStrShimeYMD)
            End If
        
            'e）出力単位が発注分類単位の場合、指定棚卸実施日で「G_中間分類棚卸F」にデータが存在するか判断
            If Not afGetChukanBunruiTanaoroshiUseFlg(xTempKigyoCd,xChukanBunruiTanaoroshiUseFlg) Then
                Exit Function
            End If

            ' ★コピー元差分★ ②－３．棚卸実施済みデータの取得（実棚データ）
            If Not afGetSVGTanaoroshiItiranhyo2014_Jittana(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R _
                                                         , xstrItemTenpoNM ,xChukanBunruiTanaoroshiUseFlg ,xTempBumonHacchuBunruiControlFlg _
                                                         , xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintJittanaRecordCnt) Then
                Exit Function
            End If
            
            '---（実棚データ存在判断）未実施データをワークに登録するかどうか判断するﾌﾗｸﾞを設定---
            If( apintJittanaMinyuryokuHyojiKubun = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES AND xTempRironchiUseFlg = 1 )Then
                If xintJittanaRecordCnt > 0 Then
                    xintRironchiInsertFlg = 1
                End If
            End If

            ' ②－４．棚卸未実施データを[W_在庫単価計算対象]に登録（理論値データ）
            If( xintRironchiInsertFlg = 1 )Then
                'ループ企業の帳票表示設定を取得
                If Not cfGetRptDispConf(aplngLogonKigyoCd, apintLogonTenpoCd, Session("Wk_ComType"),"TMP_在庫F", "企業CD", "店舗CD" _
                                      , xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
                                      , xstrItemTenpoNM, False) Then
                    apintResultCode = G_CON_RESULT_CODE_NG
                    Exit Function
                End If
            
                'ワークテーブルを登録
                If (xTempTankaCalcKubun <> P_CON_TANKA_CALC_MASTER) And (xTempTankaCalcKubunHanseihin = P_CON_TANKA_CALC_KUBUN_HAN_MASTER) And (xintDateDiff_JisshiGatudo_ShimeGatudo > 0) Then
                    '通常食材と半製品で単価取得方法が異なるので、別々に登録を行う。
                
                    '★コピー元差分★ ①通常食材の登録（単価計算区分そのままで）
                    If Not afCreateWZaikoTankaCalculateTarget_Rironchi(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R ,xstrItemTenpoNM _
                                                                     , xintDateDiff_JisshiGatudo_ShimeGatudo ,xStrShimeYMD ,xTempKeihiCheckKubun ,xTanaoroshiJisshiGatsudo ,xStrRironchiTanaoroshiTanka ,xTempTankaCalcKubun _
                                                                     , xTempBumonHacchuBunruiControlFlg ,xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintKigyoGetumatuFlg, "0") Then
                        Exit Function
                    End If
                
                    '★コピー元差分★ ②半製品食材の登録（単価計算区分はマスタ単価で）
                    If Not afCreateWZaikoTankaCalculateTarget_Rironchi(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R ,xstrItemTenpoNM _
                                                                     , xintDateDiff_JisshiGatudo_ShimeGatudo ,xStrShimeYMD ,xTempKeihiCheckKubun ,xTanaoroshiJisshiGatsudo ,"" ,P_CON_TANKA_CALC_MASTER _
                                                                     , xTempBumonHacchuBunruiControlFlg ,xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintKigyoGetumatuFlg, "1") Then
                        Exit Function
                    End If
                
                Else
                    '★コピー元差分★ 通常食材と半製品で単価計算区分が一致するので、一括で登録を行う。
                    If Not afCreateWZaikoTankaCalculateTarget_Rironchi(xTempKigyoCd ,xstrJoinSql ,xstrItemKigyoCD_L ,xstrItemKigyoNM_L ,xstrItemKigyoDisp_R ,xstrItemTenpoNM _
                                                                     , xintDateDiff_JisshiGatudo_ShimeGatudo ,xStrShimeYMD ,xTempKeihiCheckKubun ,xTanaoroshiJisshiGatsudo ,xStrRironchiTanaoroshiTanka ,xTempTankaCalcKubun _
                                                                     , xTempBumonHacchuBunruiControlFlg ,xTempHacchuBunruiUseDateFrom ,xTempHacchuBunruiUseDateTo ,xintKigyoGetumatuFlg, "") Then
                        Exit Function
                    End If
                End If
            End If
        End If
    Next
    
    afInsertWork_ZaikoTankaBatch = True
    
End Function


Function afGetSVGTanaoroshiItiranhyo2014_Jittana(vKigyoCd,vstrJoinSql _
                                               , vstrItemKigyoCD_L _
                                               , vstrItemKigyoNM_L _
                                               , vstrItemKigyoDisp_R _
                                               , vstrItemTenpoNM _
                                               , vChukanBunruiTanaoroshiUseFlg _
                                               , vTempBumonHacchuBunruiControlFlg _
                                               , vstrHacchuBunruiUseDateFrom _
                                               , vstrHacchuBunruiUseDateTo _
                                               , vintJittanaRecordCnt)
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
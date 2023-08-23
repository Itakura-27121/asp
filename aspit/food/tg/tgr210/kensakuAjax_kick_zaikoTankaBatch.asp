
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
        
        ' TODO : W_バッチ実行経過 登録件数 0 なら W_バッチ実行経過登録 と バッチ実行 をスキップ
        ' TODO : If [W_在庫単価計算対象]->登録件数 > 0  Then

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
    
        ' TODO : W_バッチ実行経過 登録件数 0 なら W_バッチ実行経過登録 と バッチ実行 をスキップ
        ' TODO : End If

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

    
    ' [W_在庫単価計算対象] ワーク事前削除
    If Not afDeleteWZaikoTankaCalculateTarget() Then
        Exit Function
    End If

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

            'a）棚卸実施日の月度を取得(csGetGetudo（検索部．棚卸実施日、①．決算日、①．月度ﾌﾗｸﾞ）)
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
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWZaikoTankaCalculateTarget(kensakuAjax_kick_zaikoTankaBatch.asp)")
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
    DIm xTempSql
    Dim xParameterList
    Dim xDBResult

    Dim xIdx
    Dim xObjArgument
    Dim xintTenpoCd

    afGetSVGTanaoroshiItiranhyo2014_Jittana = False
    
    Set xParameterList = New ParameterList
    
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_BaikaItem = True
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True

    '発注分類の絞り込み条件のセット
    apstrHacchuBunrui_tenpo = ""
    apstrHacchuBunrui_gyotai = ""
    apintHacchuBunrui_NotIncludedFlg = 0
    '発注分類マルチセレクトデータ要素を１つずつ取り出す
    For xIdx = 0 to UBound(Split(apstrHacchuBunrui,","))
        If( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) = 888888888 )Then
            '「いずれの発注分類にも含まれない食材」の場合
            apintHacchuBunrui_NotIncludedFlg = 1
        ElseIf( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) > 10000 )Then
            '業態発注分類の場合(業態の発注分類は下4ケタを発注分類とする)
            If( apstrHacchuBunrui_gyotai = "" )Then
                apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
            Else
                apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & "," & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
            End If
        Else
            '店舗発注分類の場合
            If( apstrHacchuBunrui_tenpo = "" )Then
                apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & Split(apstrHacchuBunrui,",")(xIdx)
            Else
                apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & "," & Split(apstrHacchuBunrui,",")(xIdx)
            End If
        End If
    Next 

    'SQL文（SVG_棚卸一覧表2015へ登録予定の棚卸実施済みデータを取得）
    xTempSql = ""
    xTempSql = xTempSql & " SELECT "
    xTempSql = xTempSql & "       [G_棚卸F].[企業CD]"
    xTempSql = xTempSql & "      , " & vstrItemKigyoCD_L & " AS [企業CDL]"
    xTempSql = xTempSql & "      , " & vstrItemKigyoNM_L & " AS [企業名称L]"
    If( apintFcMode = G_CON_FC_MODE_SVR )Then
        xTempSql = xTempSql & "  , WK_企業_R.企業略称 AS [企業名称SVR]"
    End If
    xTempSql = xTempSql & "      , " & vstrItemKigyoDisp_R & " AS [企業名称R]"
    xTempSql = xTempSql & "      , G_棚卸F.[店舗CD]"
    xTempSql = xTempSql & "      , " & vstrItemTenpoNM & " AS [店舗名称] "
    xTempSql = xTempSql & "      , G_棚卸F.[部門CD]"
    xTempSql = xTempSql & "      , CASE WHEN G_棚卸F.[部門CD] <> 0 THEN M_部門.[部門名称] ELSE '未設定' END AS [部門名称]"
    xTempSql = xTempSql & "      , ? AS [棚卸実施日]"
    Call xParameterList.AddVarchar( Format(apstrdateTanaoroshiDate,"yyyy年mm月dd日") & "(" & Format(apstrdateTanaoroshiDate,"aaa") & ")",20)  '棚卸実施日  , varchar(20)

    If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
        xTempSql = xTempSql & "  , 99999 AS [発注分類CD]"
        If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
            xTempSql = xTempSql & "  ,ISNULL([M_大分類].[大分類CD],0) AS [大分類CD]"
            xTempSql = xTempSql & "  ,ISNULL([M_大分類].[大分類名称], '未設定') AS [大分類名称]"
            xTempSql = xTempSql & "  ,ISNULL([M_中分類].[中分類CD],0) AS [中分類CD]"
            xTempSql = xTempSql & "  ,ISNULL([M_中分類].[中分類名称], '未設定') AS [中分類名称]"
        End If
    Else
        'もし業態の発注分類なら、発注分類CD（4桁0埋め）で先頭に"1"をつける
        xTempSql = xTempSql & "      ,ISNULL( CASE WHEN VM_発注分類.登録区分 = 0 THEN CONVERT(Numeric,VM_発注分類.[発注分類CD]) ELSE '1' + RIGHT('0000' + CONVERT(Varchar, VM_発注分類.[発注分類CD]), 4) END , 99999) AS [発注分類CD] "
        xTempSql = xTempSql & "      ,ISNULL(CASE WHEN VM_発注分類.登録区分 = 1 THEN '(業態)' + VM_発注分類.[発注分類名称] ELSE VM_発注分類.[発注分類名称] END, '未設定') AS [発注分類名称] "
        If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
            xTempSql = xTempSql & "  ,ISNULL(VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[優先順位], 9999) AS [優先順位] "
        End If
    End If
    xTempSql = xTempSql & "      , G_棚卸F.[企業食材CD]"
    xTempSql = xTempSql & "      , '' AS [企業食材名称]"   
    xTempSql = xTempSql & "      , '' AS [規格]"   
    xTempSql = xTempSql & "      , VM_中間棚卸.[棚卸数]"
    xTempSql = xTempSql & "      , 0 AS [理論値ﾌﾗｸﾞ]"
    If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
        xTempSql = xTempSql & "  , ISNULL(G_棚卸F.[棚卸金額] , 0) AS [棚卸金額]"
        xTempSql = xTempSql & "  , ISNULL(G_棚卸F.[棚卸金額] , 0) AS [実棚卸金額]"
        xTempSql = xTempSql & "  , ISNULL(VM_中間棚卸.[棚卸単価] , 0) AS [棚卸単価]"
    Else
        xTempSql = xTempSql & "  , ISNULL(食材単位棚卸金額 , 0) AS [棚卸金額]"
        xTempSql = xTempSql & "  , ISNULL(食材単位棚卸金額 , 0) AS [実棚卸金額]"
        xTempSql = xTempSql & "  , ISNULL(VM_中間棚卸.[棚卸単価] , 0) AS [棚卸単価]"
    End If
    xTempSql = xTempSql & "      , VM_中間棚卸.[単位CD]"
    xTempSql = xTempSql & "      , M_単位.[単位名称]"
    xTempSql = xTempSql & "      , VM_中間棚卸.[変換倍率]"
    xTempSql = xTempSql & "      , 0 AS [棚卸単価_出力用]"
    xTempSql = xTempSql & "      , 0 AS [棚卸金額_出力用]"
    xTempSql = xTempSql & "      , 0 AS [実棚卸金額_出力用]"
    
    ' ★コピー元差分★ ワークに登録できないので一時テーブル利用する
    xTempSql = xTempSql & "  INTO #一時テーブル_棚卸実施済み "

    xTempSql = xTempSql & "  FROM [G_棚卸F] WITH(NOLOCK) " 
    
    xTempSql = xTempSql & " INNER JOIN [M_企業食材] WITH(NOLOCK) "
    xTempSql = xTempSql & "    ON [M_企業食材].[企業CD]     = [G_棚卸F].[企業CD] "
    xTempSql = xTempSql & "   AND [M_企業食材].[企業食材CD] = [G_棚卸F].[企業食材CD] "

    xTempSql = xTempSql & "  LEFT JOIN [M_大分類] WITH(NOLOCK) "
    xTempSql = xTempSql & "    ON [M_大分類].[企業CD]   = [M_企業食材].[企業CD] "
    xTempSql = xTempSql & "   AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]  "
    
    xTempSql = xTempSql & "  LEFT JOIN [M_中分類] WITH(NOLOCK) "
    xTempSql = xTempSql & "    ON [M_中分類].[企業CD]   = [M_企業食材].[企業CD] "
    xTempSql = xTempSql & "   AND [M_中分類].[大分類CD] = [M_企業食材].[大分類CD]  "
    xTempSql = xTempSql & "   AND [M_中分類].[中分類CD] = [M_企業食材].[中分類CD]  "

    '店舗情報のSQL(店舗ログイン時以外)
    If Not apblnIsTenpo Then
        xTempSql = xTempSql & " INNER JOIN ( "
        xTempSql = xTempSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vKigyoCd, apintTenpoCd, xParameterList)
        xTempSql = xTempSql & "     ) AS WK_選択店舗"
        xTempSql = xTempSql & "     ON WK_選択店舗.企業CD = [G_棚卸F].[企業CD]"
        xTempSql = xTempSql & "     AND WK_選択店舗.店舗CD = [G_棚卸F].[店舗CD]"
    End If
    
    '帳票表示設定情報のJOIN
    xTempSql = xTempSql & vstrJoinSql
    
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU AND vChukanBunruiTanaoroshiUseFlg = 1 Then
        xTempSql = xTempSql & "    INNER JOIN G_中間分類棚卸F VM_中間棚卸 WITH(NOLOCK) "
    Else
        xTempSql = xTempSql & "    INNER JOIN G_中間棚卸F VM_中間棚卸 WITH(NOLOCK) "
    End If
    xTempSql = xTempSql & "    ON  VM_中間棚卸.年月日     = G_棚卸F.[年月日] "
    xTempSql = xTempSql & "    AND VM_中間棚卸.企業CD     = G_棚卸F.[企業CD] "
    xTempSql = xTempSql & "    AND VM_中間棚卸.店舗CD     = G_棚卸F.[店舗CD]  "
    xTempSql = xTempSql & "    AND VM_中間棚卸.部門CD     = G_棚卸F.[部門CD]  "
    xTempSql = xTempSql & "    AND VM_中間棚卸.企業食材CD = G_棚卸F.[企業食材CD] "
    
    If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_KIGYO OR ( vTempBumonHacchuBunruiControlFlg = 1 ) Then
        If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
            OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" ) _
               OR ( vTempBumonHacchuBunruiControlFlg = 1 ) Then
            xTempSql = xTempSql & "    LEFT JOIN ( "
            xTempSql = xTempSql & "    SELECT  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
            xTempSql = xTempSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
            xTempSql = xTempSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
            xTempSql = xTempSql & "           , 0 AS 登録区分 "
            If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
                OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
                xTempSql = xTempSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
                xTempSql = xTempSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
            End If
            xTempSql = xTempSql & "    FROM M_ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
            '<< ここでは発注分類の使用開始日、使用終了日は加味しない >>
            xTempSql = xTempSql & "    INNER JOIN M_発注分類 WITH(NOLOCK) "
            xTempSql = xTempSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_発注分類.企業CD"
            xTempSql = xTempSql & "       AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD     = M_発注分類.店舗CD"
            xTempSql = xTempSql & "       AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
            
            '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
            xTempSql = xTempSql & "       AND ( M_発注分類.[使用区分] = 0 OR M_発注分類.[使用区分] = 2 ) "
            xTempSql = xTempSql & "    UNION "
            xTempSql = xTempSql & "    SELECT  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
            xTempSql = xTempSql & "           ,M_店舗.店舗CD "
            xTempSql = xTempSql & "           ,食材CD "
            xTempSql = xTempSql & "           , 1 AS 登録区分 "
            If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
                OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
                xTempSql = xTempSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
                xTempSql = xTempSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
            End If
            xTempSql = xTempSql & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ WITH(NOLOCK) "
            xTempSql = xTempSql & "    INNER JOIN M_店舗 WITH(NOLOCK)"
            xTempSql = xTempSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD"
            xTempSql = xTempSql & "       AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD"
            '<< ここでは発注分類の使用開始日、使用終了日は加味しない >>
            xTempSql = xTempSql & "    INNER JOIN M_業態発注分類 WITH(NOLOCK) "
            xTempSql = xTempSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_業態発注分類.企業CD"
            xTempSql = xTempSql & "       AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD     = M_業態発注分類.業態CD"
            xTempSql = xTempSql & "       AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
            
            '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
            xTempSql = xTempSql & "       AND ( M_業態発注分類.[使用区分] = 0 OR M_業態発注分類.[使用区分] = 2 ) "
            xTempSql = xTempSql & "    ) AS VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ "
            xTempSql = xTempSql & "    ON  VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.企業CD = G_棚卸F.[企業CD] "
            xTempSql = xTempSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.店舗CD = G_棚卸F.[店舗CD]  "
            xTempSql = xTempSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.食材CD = G_棚卸F.[企業食材CD] "
            '中間分類棚卸を見ている際は、中間分類棚卸の発注分類CDと紐付ける。
            If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU AND vChukanBunruiTanaoroshiUseFlg = 1 Then
                xTempSql = xTempSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD = VM_中間棚卸.発注分類CD "
                xTempSql = xTempSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分   = VM_中間棚卸.登録区分 "
            End If
        End If
    End If
    
    '発注分類単位の場合、発注分類ごとの食材単位の棚卸金額のサブクエリを生成し、INNER JOINする
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
        xTempSql = xTempSql & "    INNER JOIN ( "
        xTempSql = xTempSql & "            SELECT "
        xTempSql = xTempSql & "                年月日 "
        xTempSql = xTempSql & "               ,企業CD "
        xTempSql = xTempSql & "               ,店舗CD "
        xTempSql = xTempSql & "               ,部門CD "
        If vChukanBunruiTanaoroshiUseFlg = 1 Then
            xTempSql = xTempSql & "           ,発注分類CD "
        End If
        xTempSql = xTempSql & "               ,企業食材CD "
        xTempSql = xTempSql & "               ,SUM(棚卸金額)  AS 食材単位棚卸金額 "
        If vChukanBunruiTanaoroshiUseFlg = 1 Then
            xTempSql = xTempSql & "        FROM G_中間分類棚卸F WITH(NOLOCK) "
        Else
            xTempSql = xTempSql & "        FROM G_中間棚卸F WITH(NOLOCK) "
        End If
        xTempSql = xTempSql & "            GROUP BY "
        xTempSql = xTempSql & "                年月日 "
        xTempSql = xTempSql & "               ,企業CD "
        xTempSql = xTempSql & "               ,店舗CD "
        xTempSql = xTempSql & "               ,部門CD "
        If vChukanBunruiTanaoroshiUseFlg = 1 Then
            xTempSql = xTempSql & "           ,発注分類CD "
        End If
        xTempSql = xTempSql & "               ,企業食材CD "
        xTempSql = xTempSql & "    ) VM_中間棚卸_食材単位集計 "
        xTempSql = xTempSql & "    ON  VM_中間棚卸_食材単位集計.年月日     = G_棚卸F.[年月日] "
        xTempSql = xTempSql & "    AND VM_中間棚卸_食材単位集計.企業CD     = G_棚卸F.[企業CD] "
        xTempSql = xTempSql & "    AND VM_中間棚卸_食材単位集計.店舗CD     = G_棚卸F.[店舗CD]  "
        xTempSql = xTempSql & "    AND VM_中間棚卸_食材単位集計.部門CD     = G_棚卸F.[部門CD]  "
        If vChukanBunruiTanaoroshiUseFlg = 1 Then
            xTempSql = xTempSql & " AND VM_中間棚卸_食材単位集計.発注分類CD = VM_中間棚卸.[発注分類CD]   "
        End If
        xTempSql = xTempSql & "    AND VM_中間棚卸_食材単位集計.企業食材CD = G_棚卸F.[企業食材CD] "
    End If
    
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
        xTempSql = xTempSql & "    LEFT JOIN ( "
        xTempSql = xTempSql & "    SELECT "
        xTempSql = xTempSql & "       M_発注分類.企業CD "
        xTempSql = xTempSql & "      ,M_発注分類.店舗CD "
        xTempSql = xTempSql & "      ,M_発注分類.発注分類CD "
        xTempSql = xTempSql & "      ,M_発注分類.発注分類名称 "
        xTempSql = xTempSql & "      ,M_発注分類.使用開始日 "
        xTempSql = xTempSql & "      ,M_発注分類.使用終了日 "
        xTempSql = xTempSql & "      ,0 AS 登録区分 "
        xTempSql = xTempSql & "    FROM M_発注分類 WITH(NOLOCK) "
        xTempSql = xTempSql & "    UNION "
        xTempSql = xTempSql & "    SELECT "
        xTempSql = xTempSql & "       M_業態発注分類.企業CD "
        xTempSql = xTempSql & "      ,M_店舗.店舗CD "
        xTempSql = xTempSql & "      ,M_業態発注分類.発注分類CD "
        xTempSql = xTempSql & "      ,M_業態発注分類.発注分類名称 "
        xTempSql = xTempSql & "      ,M_業態発注分類.使用開始日 "
        xTempSql = xTempSql & "      ,M_業態発注分類.使用終了日 "
        xTempSql = xTempSql & "      ,1 AS 登録区分 "
        xTempSql = xTempSql & "    FROM M_業態発注分類 WITH(NOLOCK) "
        xTempSql = xTempSql & "    INNER JOIN M_店舗 WITH(NOLOCK)"
        xTempSql = xTempSql & "        ON M_業態発注分類.企業CD  = M_店舗.企業CD"
        xTempSql = xTempSql & "       AND M_業態発注分類.業態CD  = M_店舗.業態CD"
        xTempSql = xTempSql & "    ) AS VM_発注分類 "
        xTempSql = xTempSql & "    ON  VM_発注分類.企業CD     = G_棚卸F.[企業CD] "
        xTempSql = xTempSql & "    AND VM_発注分類.店舗CD     = G_棚卸F.[店舗CD]  "
        '中間分類棚卸を見ている際は、中間分類棚卸の発注分類CDと紐付ける。それ以外は店舗ｵｰﾀﾞﾌﾞｯｸと紐付ける
        If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU AND vChukanBunruiTanaoroshiUseFlg = 1 Then
            xTempSql = xTempSql & "    AND VM_発注分類.発注分類CD = VM_中間棚卸.発注分類CD "
            xTempSql = xTempSql & "    AND VM_発注分類.登録区分   = VM_中間棚卸.登録区分 "
        Else
            xTempSql = xTempSql & "    AND VM_発注分類.発注分類CD = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD "
            xTempSql = xTempSql & "    AND VM_発注分類.登録区分   = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 "
        End If
    End If
    
    xTempSql = xTempSql & "    LEFT JOIN M_部門 WITH(NOLOCK) "
    xTempSql = xTempSql & "    ON  M_部門.企業CD = G_棚卸F.[企業CD] "
    xTempSql = xTempSql & "    AND M_部門.店舗CD = G_棚卸F.[店舗CD]  "
    xTempSql = xTempSql & "    AND M_部門.部門CD = G_棚卸F.[部門CD]  "
    
    If( vTempBumonHacchuBunruiControlFlg = 1 )Then
        xTempSql = xTempSql & "    LEFT JOIN M_部門発注分類選択 WITH(NOLOCK) "
        xTempSql = xTempSql & "    ON  M_部門発注分類選択.企業CD = G_棚卸F.[企業CD]  "
        xTempSql = xTempSql & "    AND M_部門発注分類選択.店舗CD = G_棚卸F.[店舗CD]  "
        xTempSql = xTempSql & "    AND M_部門発注分類選択.部門CD = G_棚卸F.[部門CD]  "
        If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
            OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
           xTempSql = xTempSql & "    AND M_部門発注分類選択.発注分類CD = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[発注分類CD]  "
        End If
        xTempSql = xTempSql & "    AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ "
        xTempSql = xTempSql & "            = ( CASE WHEN VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
        xTempSql = xTempSql & "                     THEN 1 "
        xTempSql = xTempSql & "                     ELSE 0 END ) "
    End If

    xTempSql = xTempSql & "    LEFT JOIN M_単位 WITH(NOLOCK) "
    xTempSql = xTempSql & "    ON  M_単位.単位CD = VM_中間棚卸.[単位CD] "
    
    xTempSql = xTempSql & "    WHERE "
    xTempSql = xTempSql & "          G_棚卸F.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '【企業CD】                ,numeric(8,0)
    
    If apblnIsTenpo Then
    '店舗ログイン時は、条件を追加
        xTempSql = xTempSql & "  AND G_棚卸F.店舗CD = ? "
        Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)     '【店舗CD】                ,numeric(4,0)
    End If
    
    xTempSql = xTempSql & "      AND G_棚卸F.年月日 = ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)     '【検索部．棚卸実施日】    ,varchar(10)
    
    If( apintJittanaHyojiKubun = P_CON_JITTANA_HYOJI_KUBUN_NO )Then
        xTempSql = xTempSql & "  AND VM_中間棚卸.棚卸数 <> 0 "             '【検索部．実棚表示区分】
    End If
    
    If( apintBumonCd <> 0 )Then
        If( apintBumonCd = -1 )Then
            xTempSql = xTempSql & " AND G_棚卸F.部門CD = 0 "
        Else
            xTempSql = xTempSql & " AND G_棚卸F.部門CD = ? "
            Call xParameterList.AddNumeric(apintBumonCd, 4, 0)      '【検索部．選択部門CD】    ,numeric(4,0)
        End If
    End If
    
    If( apintDaiBunrui <> 0 )Then
        xTempSql = xTempSql & "  AND [M_大分類].大分類CD = ? "
        Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)        '【検索部．大分類CD】      ,numeric(4,0)
    End If
    
    If( apintChuBunrui <> 0 )Then
        xTempSql = xTempSql & "  AND [M_中分類].中分類CD = ? "
        Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)        '【検索部．中分類CD】      ,numeric(4,0)
    End If

    If apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" Then
        
        If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" OR apintHacchuBunrui_NotIncludedFlg = 1 )Then
            xTempSql = xTempSql & " AND ( "

            '店舗発注分類が含まれていた場合の条件指定
            If( apstrHacchuBunrui_tenpo <> "" )Then
                For xIdx = 0 to UBound(Split(apstrHacchuBunrui_tenpo,","))
                    If( xIdx = 0 )Then
                        xTempSql = xTempSql & "  ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
                    Else
                        xTempSql = xTempSql & "  , ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
                    End If
                Next
                xTempSql = xTempSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
                
                '発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
                If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
                    xTempSql = xTempSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
                End If
                xTempSql = xTempSql & " ) "
            End If
            
            '業態発注分類が含まれていた場合の条件指定
            If( apstrHacchuBunrui_gyotai <> "" )Then
                For xIdx = 0 to UBound(Split(apstrHacchuBunrui_gyotai,","))
                    If( xIdx = 0 )Then
                        If( apstrHacchuBunrui_tenpo <> "" )Then
                            xTempSql = xTempSql & " OR "
                        End If
                        xTempSql = xTempSql & "  ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
                    Else
                        xTempSql = xTempSql & "  , ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
                    End If
                Next
                xTempSql = xTempSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 1 "
                
                '発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
                If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
                    xTempSql = xTempSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
                End If
                xTempSql = xTempSql & " ) "
            End If
            
            '「いずれの発注分類にも含まれない食材」が選択されていた場合の条件指定（発注分類の使用期間も加味する）
            If( apintHacchuBunrui_NotIncludedFlg = 1 )Then
                If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" )Then
                    xTempSql = xTempSql & " OR "
                End If
                xTempSql = xTempSql & "  NOT (EXISTS "
                xTempSql = xTempSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
                xTempSql = xTempSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
                xTempSql = xTempSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
                xTempSql = xTempSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
                xTempSql = xTempSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                xTempSql = xTempSql & " AND [M_発注分類].[使用開始日] <= ?"
                xTempSql = xTempSql & " AND [M_発注分類].[使用終了日] >= ?"
                xTempSql = xTempSql & " AND [M_発注分類].[使用区分] IN (0, 2)"
                Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
                Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)     '使用終了日…Varchar(10)
                If( vTempBumonHacchuBunruiControlFlg = 1 )Then
                    xTempSql = xTempSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
                    xTempSql = xTempSql & " ON [M_部門発注分類選択].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[部門CD] = G_棚卸F.[部門CD] "
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"    '1：店舗発注分類
                End If
                xTempSql = xTempSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = [G_棚卸F].[企業CD]"
                xTempSql = xTempSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = [G_棚卸F].[店舗CD]"
                xTempSql = xTempSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [G_棚卸F].[企業食材CD]"
                xTempSql = xTempSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
                xTempSql = xTempSql & ")"
                xTempSql = xTempSql & " OR EXISTS "
                xTempSql = xTempSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
                xTempSql = xTempSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
                xTempSql = xTempSql & " ON [M_店舗].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
                xTempSql = xTempSql & " AND [M_店舗].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
                xTempSql = xTempSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
                xTempSql = xTempSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
                xTempSql = xTempSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
                xTempSql = xTempSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                xTempSql = xTempSql & " AND [M_業態発注分類].[使用開始日] <= ?"
                xTempSql = xTempSql & " AND [M_業態発注分類].[使用終了日] >= ?"
                xTempSql = xTempSql & " AND [M_業態発注分類].[使用区分] IN (0, 2)"
                Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
                Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)     '使用終了日…Varchar(10)
                If( vTempBumonHacchuBunruiControlFlg = 1 )Then
                    xTempSql = xTempSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
                    xTempSql = xTempSql & " ON [M_部門発注分類選択].[企業CD] = [M_店舗].[企業CD]"
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[部門CD] = G_棚卸F.[部門CD] "
                    xTempSql = xTempSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"    '0：業態発注分類
                End If
                xTempSql = xTempSql & " WHERE [M_店舗].[企業CD] = [G_棚卸F].[企業CD]"
                xTempSql = xTempSql & " AND [M_店舗].[店舗CD] = [G_棚卸F].[店舗CD]"
                xTempSql = xTempSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = [G_棚卸F].[企業食材CD]"
                xTempSql = xTempSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
                xTempSql = xTempSql & ")"
                xTempSql = xTempSql & ")"
            End If
            xTempSql = xTempSql & "  ) "
        End If
    End If
    
    '発注単位以外であれば、食材単位でGROUP化する、
    If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
        xTempSql = xTempSql & "  GROUP BY"
        xTempSql = xTempSql & "       [G_棚卸F].[企業CD]"
                
        If( vstrItemKigyoCD_L <> "NULL" )Then
            xTempSql = xTempSql & "      , " & vstrItemKigyoCD_L 
        End If
        
        If( vstrItemKigyoNM_L <> "NULL" )Then
            xTempSql = xTempSql & "      , " & vstrItemKigyoNM_L
        End If
        
        If( apintFcMode = G_CON_FC_MODE_SVR )Then
            xTempSql = xTempSql & "      , WK_企業_R.企業略称"
        End If
        
        If( vstrItemKigyoDisp_R <> "NULL" )Then
            xTempSql = xTempSql & "      , " & vstrItemKigyoDisp_R 
        End If
        
        xTempSql = xTempSql & "     , G_棚卸F.[店舗CD]"
        
        If( vstrItemTenpoNM <> "NULL")Then
            xTempSql = xTempSql & "     , " & vstrItemTenpoNM
        End If
        
        xTempSql = xTempSql & "     , G_棚卸F.[部門CD]"
        xTempSql = xTempSql & "     , CASE"
        xTempSql = xTempSql & "       WHEN G_棚卸F.[部門CD] <> 0"
        xTempSql = xTempSql & "       THEN M_部門.[部門名称]"
        xTempSql = xTempSql & "       ELSE '未設定'"
        xTempSql = xTempSql & "       END"
        xTempSql = xTempSql & "     , G_棚卸F.[企業食材CD]"
        xTempSql = xTempSql & "     , VM_中間棚卸.[棚卸数]"
        If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
            xTempSql = xTempSql & "      ,      ISNULL(G_棚卸F.[棚卸金額] , 0)"
            xTempSql = xTempSql & "      ,      ISNULL(G_棚卸F.[棚卸金額] , 0)"
            xTempSql = xTempSql & "      ,  ISNULL(VM_中間棚卸.[棚卸単価] , 0)"
        Else
            xTempSql = xTempSql & "      ,  ISNULL(VM_中間棚卸.[棚卸金額] , 0)"
            xTempSql = xTempSql & "      ,  ISNULL(VM_中間棚卸.[棚卸金額] , 0)"
            xTempSql = xTempSql & "      ,  ISNULL(VM_中間棚卸.[棚卸単価] , 0)"
        End If
        xTempSql = xTempSql & "     , VM_中間棚卸.[単位CD]"
        xTempSql = xTempSql & "     , M_単位.[単位名称]"
        xTempSql = xTempSql & "     , VM_中間棚卸.[変換倍率]"
        If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
            xTempSql = xTempSql & "      ,[M_大分類].[大分類CD]"
            xTempSql = xTempSql & "      ,[M_大分類].[大分類名称]"
            xTempSql = xTempSql & "      ,[M_中分類].[中分類CD]"
            xTempSql = xTempSql & "      ,[M_中分類].[中分類名称]"
        End If
    End If
    
    ' ★コピー元差分★ ワークに登録できないので一時テーブル利用する
    xSql = ""
    xSql = xSql & "SELECT * "
    xSql = xSql & "  FROM #一時テーブル_棚卸実施済み AS temp_tbl "

    If xObjArgument.IsUseTmpTable Then
        xObjArgument.Hint_LoopJoinAdd = True
        '新共通（中間テーブル利用する）
        If apblnIsTenpo Then
            '店舗ログイン時
            xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintLogonTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        Else
            '店舗INDEX→店舗CDに変換
            xintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", vKigyoCd, apintTenpoCd, apblnConst_DebugMode)  
            xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,xintTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        End If
    Else
        '旧共通（中間テーブル利用しない）
        xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TMP_企業店舗食材一覧 "
    End If
    xSql = xSql & "    ON TMP_企業店舗食材一覧.[企業CD]     = temp_tbl.[企業CD] "
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[店舗CD]     = temp_tbl.[店舗CD]  "
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[企業食材CD] = temp_tbl.[企業食材CD] "
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[開始日]     <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "   AND TMP_企業店舗食材一覧.[終了日]     > ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    ' ★コピー元差分★ 
    '   コピー元：ISNULL(TMP_企業店舗食材一覧.[企業食材CD], '') ⇒ 行番号をNULLで更新 ⇒ 行番号がNULLのレコードをDELETE
    '   コピー先：ISNULL(TMP_企業店舗食材一覧.[企業食材CD], '') 以外を取得
    xSql = xSql & "   AND ISNULL(TMP_企業店舗食材一覧.[企業食材CD], '') <> '' "


    xParameterList.CommandTimeout = 120
    
    ' ★コピー元差分★ ワークに登録できないので一時テーブル利用する
    '一時テーブル作成のSQLと作成した一時テーブルを使用するSQLを関数で実行できる形に生成
    xSql = cfTwoSqlToOneSql(xTempSql, xSql, xParameterList)
    
    'SELECT実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetSVGTanaoroshiItiranhyo2014_Jittana(kensakuAjax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        ' 件数取得
        vintJittanaRecordCnt = xDBResult.RecordCnt
    Case SQL_DATA_NONE
        ' 件数取得
        vintJittanaRecordCnt = 0
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Set xObjArgument = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    Set xObjArgument = Nothing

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
    Dim xResultCode
    
    Dim xObjArgument
    Dim xIdx
    Dim xFromDate
    Dim xintTenpoCd

    afCreateWZaikoTankaCalculateTarget_Rironchi = False
    
    ' TODO: 後で
    
    Set xParameterList = New ParameterList
    
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai
    xObjArgument.Select_BaikaItem = True
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True

    '発注分類の絞り込み条件のセット
    apstrHacchuBunrui_tenpo = ""
    apstrHacchuBunrui_gyotai = ""
    apintHacchuBunrui_NotIncludedFlg = 0
    '発注分類マルチセレクトデータ要素を１つずつ取り出す
    For xIdx = 0 to UBound(Split(apstrHacchuBunrui,","))
        If( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) = 888888888 )Then
            '「いずれの発注分類にも含まれない食材」の場合
            apintHacchuBunrui_NotIncludedFlg = 1
        ElseIf( CDbl(Split(apstrHacchuBunrui,",")(xIdx)) > 10000 )Then
            '業態発注分類の場合(業態の発注分類は下4ケタを発注分類とする)
            If( apstrHacchuBunrui_gyotai = "" )Then
                apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
            Else
                apstrHacchuBunrui_gyotai = apstrHacchuBunrui_gyotai & "," & CDbl(Right(Split(apstrHacchuBunrui,",")(xIdx),4))
            End If
        Else
            '店舗発注分類の場合
            If( apstrHacchuBunrui_tenpo = "" )Then
                apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & Split(apstrHacchuBunrui,",")(xIdx)
            Else
                apstrHacchuBunrui_tenpo = apstrHacchuBunrui_tenpo & "," & Split(apstrHacchuBunrui,",")(xIdx)
            End If
        End If
    Next

    '棚卸日-2か月の日付をFromとして設定（実績データ取得の条件を絞る）
    xFromDate = Format(DateAdd("m",-2,apstrdateTanaoroshiDate),"yyyy/mm/dd")

    'SQL文
    xSql = ""
    xSql = xSql & "INSERT "
    xSql = xSql & " INTO [SVG_棚卸一覧表2015] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & "  , [AspitID]"
    xSql = xSql & "  , [企業CD]"
    xSql = xSql & "  , [企業CDL]"
    xSql = xSql & "  , [企業名称L]"
    If( apintFcMode = G_CON_FC_MODE_SVR )Then
        xSql = xSql & "  , [企業名称SVR]"
    End If
    xSql = xSql & "  , [企業名称R]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [店舗名称]"
    xSql = xSql & "  , [部門CD]"
    xSql = xSql & "  , [部門名称]"
    xSql = xSql & "  , [棚卸実施日]"
    
    xSql = xSql & "  , [発注分類CD]"
    If apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
        xSql = xSql & "  , [発注分類名称]"
        If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
            xSql = xSql & "  , [優先順位]"
        End If
    End If
    
    If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
        xSql = xSql & "  , [大分類CD]"
        xSql = xSql & "  , [大分類名称]"
        xSql = xSql & "  , [中分類CD]"
        xSql = xSql & "  , [中分類名称]"
    End If
    xSql = xSql & "  , [企業食材CD]"
    xSql = xSql & "  , [企業食材名称]"
    xSql = xSql & "  , [規格]"
    xSql = xSql & "  , [棚卸数]"
    xSql = xSql & "  , [理論値ﾌﾗｸﾞ]"
    xSql = xSql & "  , [棚卸金額]"
    xSql = xSql & "  , [実棚卸金額]"
    xSql = xSql & "  , [棚卸単価]"
    xSql = xSql & "  , [単位CD]"
    xSql = xSql & "  , [単位名称]"
    xSql = xSql & "  , [変換倍率]"
    xSql = xSql & "  , [行番号]"
    xSql = xSql & "  , [合計用実棚卸金額] "
    xSql = xSql & "  , [明細罫線ﾌﾗｸﾞ] "
    xSql = xSql & "  , [最終棚卸日] "
    xSql = xSql & "  , [棚卸単価_出力用]"
    xSql = xSql & "  , [棚卸金額_出力用]"
    xSql = xSql & "  , [実棚卸金額_出力用]"
    xSql = xSql & "  , [新消費税区分開始日]"
    xSql = xSql & "  , [消費税区分]"
    xSql = xSql & "  , [新消費税区分]"
    xSql = xSql & "  , [消費税率区分]"
    xSql = xSql & "  , [税込食材単価金額表示区分]"
    xSql = xSql & "  , [消費税端数処理区分]"

    xSql = xSql & " ) "
    xSql = xSql & " SELECT ? AS [作成日時] "
    xSql = xSql & "      , ? AS [AspitID]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID:Nvarchar(60)
    xSql = xSql & "      ,[TMP_在庫F].[企業CD]"
    xSql = xSql & "      , " & vstrItemKigyoCD_L & " AS [企業CDL]"
    xSql = xSql & "      , " & vstrItemKigyoNM_L & " AS [企業名称L]"
    If( apintFcMode = G_CON_FC_MODE_SVR )Then
        xSql = xSql & "      , WK_企業_R.企業略称 AS [企業名称SVR]"
    End If
    xSql = xSql & "      , " & vstrItemKigyoDisp_R & " AS [企業名称R]"
    xSql = xSql & "      ,[TMP_在庫F].[店舗CD]"
    xSql = xSql & "      , " & vstrItemTenpoNM & " AS [店舗名称] "
    xSql = xSql & "      ,[TMP_在庫F].[部門CD]"
    xSql = xSql & "      ,CASE WHEN [TMP_在庫F].[部門CD] <> 0 THEN M_部門.[部門名称] ELSE '未設定' END "
    xSql = xSql & "      ,   ? AS [棚卸実施日]"
    Call xParameterList.AddVarchar( Format(apstrdateTanaoroshiDate,"yyyy年mm月dd日") & "(" & Format(apstrdateTanaoroshiDate,"aaa") & ")",20)  '棚卸実施日  , varchar(20)
    
    If apintShuturyokuTanni <> P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU Then
        xSql = xSql & "      , 99999 AS [発注分類CD]"
        If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
            xSql = xSql & "      ,TMP_企業店舗食材一覧.[大分類CD]"
            xSql = xSql & "      ,              ISNULL([大分類名称], '未設定')"
            xSql = xSql & "      ,TMP_企業店舗食材一覧.[中分類CD]"
            xSql = xSql & "      ,              ISNULL([中分類名称], '未設定')"
        End If
        xSql = xSql & "      ,         [TMP_在庫F].[企業食材CD]"
    Else
        xSql = xSql & "      ,  CASE WHEN VM_発注分類.登録区分 = 0 THEN VM_発注分類.[発注分類CD] ELSE '1' + RIGHT('000' + CONVERT(Varchar, VM_発注分類.[発注分類CD]), 3) END "
        xSql = xSql & "      ,IsNull(VM_発注分類.[発注分類名称], '未設定')"
        If apintHyojijun = P_CON_HYOJIJUN_HACCHUBUNRUI Then
            xSql = xSql & "      ,IsNull(VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[優先順位], 9999)"
        End If
        xSql = xSql & "      ,             G_棚卸F.[企業食材CD]"
    End If
    xSql = xSql & "      ,TMP_企業店舗食材一覧.[企業食材名称]"
    xSql = xSql & "      ,TMP_企業店舗食材一覧.[規格]"
    xSql = xSql & "      ,ISNULL(TMP_最終棚卸数.棚卸数,TMP_在庫F.前月末棚卸数) AS 棚卸数 "
    xSql = xSql & "      ,                1 AS [理論値ﾌﾗｸﾞ]"
    If( vTempTankaCalcKubun = P_CON_TANKA_CALC_MASTER )Then
        xSql = xSql & "      , ROUND( (" & afGetSqlRironchiTanaoroshiTanka_MasterTanka(xParameterList) & ") * ISNULL(TMP_最終棚卸数.棚卸数,TMP_在庫F.前月末棚卸数) , 0) AS 棚卸金額 "
        xSql = xSql & "      , 0 AS 実棚卸金額 "
        xSql = xSql & "      ,    " & afGetSqlRironchiTanaoroshiTanka_MasterTanka(xParameterList) & " AS 棚卸単価 "
    Else
        xSql = xSql & "      , ROUND(" & vStrRironchiTanaoroshiTanka & " * ISNULL(TMP_最終棚卸数.棚卸数,TMP_在庫F.前月末棚卸数), 0) AS 棚卸金額 "
        xSql = xSql & "      , 0 AS 実棚卸金額 "
        xSql = xSql & "      ,    " &  vStrRironchiTanaoroshiTanka & " AS 棚卸単価 "
    End If
    xSql = xSql & "      , CASE WHEN TMP_企業店舗食材一覧.半製品区分 = 0 "
    xSql = xSql & "        THEN TMP_企業店舗食材一覧.[単価単位] "
    xSql = xSql & "        ELSE TMP_企業店舗食材一覧.本部在庫単位 END AS 単位CD "
    xSql = xSql & "      ,              M_単位.[単位名称]"
    xSql = xSql & "      ,                1 AS [変換倍率]"
    xSql = xSql & "      ,                1 AS [行番号]"
    xSql = xSql & "      ,                0 AS [合計用実棚卸金額] "
    xSql = xSql & "      ,                0 AS [明細罫線ﾌﾗｸﾞ] "
    xSql = xSql & "      , TMP_最終棚卸日.[最終棚卸日] "
    xSql = xSql & "      ,          0 AS [棚卸単価_出力用]"
    xSql = xSql & "      ,          0 AS [棚卸金額_出力用]"
    xSql = xSql & "      ,          0 AS [実棚卸金額_出力用]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[新消費税区分開始日]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[消費税区分]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[新消費税区分]"
    xSql = xSql & "      ,          TMP_企業店舗食材一覧.[消費税率区分]"
    xSql = xSql & "      ,          M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分]"
    xSql = xSql & "      ,          M_企業仕入先.[消費税端数処理区分]"
    
    xSql = xSql & "  FROM "
    xSql = xSql & "    ( SELECT  "
    xSql = xSql & "         企業CD "
    xSql = xSql & "        ,店舗CD "
    xSql = xSql & "        ,部門CD "
    xSql = xSql & "        ,企業食材CD "
    xSql = xSql & "        ,年月 "
    xSql = xSql & "        ,前月末棚卸数 "
    If( vintDateDiff_JisshiGatudo_ShimeGatudo > 0  )Then
        xSql = xSql & "      FROM [G_在庫F] " 
    Else
        If( vTempTankaCalcKubun <> P_CON_TANKA_CALC_MASTER )Then
            xSql = xSql & "        , " & vStrRironchiTanaoroshiTanka
        End If
        xSql = xSql & "      FROM [G_在庫履歴F] " 
    End If
    xSql = xSql & "     ) AS TMP_在庫F "

    '店舗情報のSQL(店舗ログイン時以外)
    If Not apblnIsTenpo Then
        '店舗情報のSQL
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql &       cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, vKigyoCd, apintTenpoCd, xParameterList)
        xSql = xSql & "     ) AS WK_選択店舗"
        xSql = xSql & "     ON WK_選択店舗.企業CD = [TMP_在庫F].[企業CD]"
        xSql = xSql & "     AND WK_選択店舗.店舗CD = [TMP_在庫F].[店舗CD]"
    End If
    
    '帳票表示設定情報のJOIN
    xSql = xSql & vstrJoinSql
    
    '最終棚卸日のJOIN
    xSql = xSql & "    LEFT JOIN ( "
    xSql = xSql & "        SELECT "
    xSql = xSql & "            企業CD "
    xSql = xSql & "          , 店舗CD "
    xSql = xSql & "          , 部門CD "
    xSql = xSql & "          , MAX(年月日) AS 最終棚卸日 "
    xSql = xSql & "          , 企業食材CD "
    xSql = xSql & "        FROM G_棚卸F "
    xSql = xSql & "        WHERE "
    xSql = xSql & "             G_棚卸F.年月日 > ? "
    xSql = xSql & "         AND G_棚卸F.年月日 < ? "
    Call xParameterList.AddVarchar(vStrShimeYMD, 10)             '締年月日   ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD "
    xSql = xSql & "          , 店舗CD "
    xSql = xSql & "          , 部門CD "
    xSql = xSql & "          , 企業食材CD "
    xSql = xSql & "    )   AS TMP_最終棚卸日 "
    xSql = xSql & "    ON  TMP_最終棚卸日.企業CD     = TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.店舗CD     = TMP_在庫F.[店舗CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.部門CD     = TMP_在庫F.[部門CD] "
    xSql = xSql & "    AND TMP_最終棚卸日.企業食材CD = TMP_在庫F.[企業食材CD] "
    
    '最終棚卸数のJOIN
    xSql = xSql & "    LEFT JOIN G_棚卸F AS TMP_最終棚卸数 "
    xSql = xSql & "    ON  TMP_最終棚卸数.企業CD     =      TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.店舗CD     =      TMP_在庫F.[店舗CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.部門CD     =      TMP_在庫F.[部門CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.企業食材CD =      TMP_在庫F.[企業食材CD] "
    xSql = xSql & "    AND TMP_最終棚卸数.年月日     = TMP_最終棚卸日.[最終棚卸日] "
    If xObjArgument.IsUseTmpTable Then
        '新共通（中間テーブル利用する）
        If apblnIsTenpo Then
            xSql = xSql & "    INNER JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,apintLogonTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        Else
            '店舗INDEX→店舗CDに変換
            xintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", vKigyoCd, apintTenpoCd, apblnConst_DebugMode)  
            xSql = xSql & "    INNER JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(vKigyoCd,xintTenpoCd,xObjArgument) & ") AS TMP_企業店舗食材一覧 "
        End If
    Else
        '旧共通（中間テーブル利用しない）
        xSql = xSql & "    INNER JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TMP_企業店舗食材一覧 "
    End If
    xSql = xSql & "    ON  TMP_企業店舗食材一覧.企業CD     = TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND TMP_企業店舗食材一覧.店舗CD     = TMP_在庫F.[店舗CD]  "
    xSql = xSql & "    AND TMP_企業店舗食材一覧.企業食材CD = TMP_在庫F.[企業食材CD] "
    xSql = xSql & "    AND TMP_企業店舗食材一覧.開始日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "    AND TMP_企業店舗食材一覧.終了日 > ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

    xSql = xSql & "     LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "         ON TMP_在庫F.[企業CD] = M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] "

    xSql = xSql & "     LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
    xSql = xSql & "         ON TMP_企業店舗食材一覧.[企業CD] = M_企業仕入先.[企業CD] "
    xSql = xSql & "         AND TMP_企業店舗食材一覧.[仕入先CD] = M_企業仕入先.[仕入先CD] "
    
    '単価について、マスタ単価以外(月別総平均単価と最終仕入単価)に関しては、ビューを使用する
    If( vTempTankaCalcKubun <> P_CON_TANKA_CALC_MASTER )Then
        If( vintDateDiff_JisshiGatudo_ShimeGatudo > 1 )Then
            xSql = xSql & " LEFT JOIN VG_在庫評価単価_翌月 "
            xSql = xSql & "    ON  VG_在庫評価単価_翌月.企業CD     = TMP_在庫F.[企業CD] "
            xSql = xSql & "    AND VG_在庫評価単価_翌月.店舗CD     = TMP_在庫F.[店舗CD]  "
            xSql = xSql & "    AND VG_在庫評価単価_翌月.部門CD     = TMP_在庫F.[部門CD]  "
            xSql = xSql & "    AND VG_在庫評価単価_翌月.企業食材CD = TMP_在庫F.[企業食材CD] "
        Else
            xSql = xSql & " LEFT JOIN VG_在庫評価単価_当月 "
            xSql = xSql & "    ON  VG_在庫評価単価_当月.企業CD     = TMP_在庫F.[企業CD] "
            xSql = xSql & "    AND VG_在庫評価単価_当月.店舗CD     = TMP_在庫F.[店舗CD]  "
            xSql = xSql & "    AND VG_在庫評価単価_当月.部門CD     = TMP_在庫F.[部門CD]  "
            xSql = xSql & "    AND VG_在庫評価単価_当月.企業食材CD = TMP_在庫F.[企業食材CD] "
        End If
    End If
    
    '発注分類セレクトが使用可能な時( 表示順：食材コード順 かつ 出力単位：店舗単位(食材単位) )で、発注分類セレクトで選択なし以外の項目が選ばれていた時
    'または、[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]が１だったとき
    If ( apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI AND apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_CODE AND Left(apstrHacchuBunrui,1) <> "0" ) OR ( vTempBumonHacchuBunruiControlFlg = 1 ) Then
        xSql = xSql & "    LEFT JOIN ( "
        xSql = xSql & "    SELECT  M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
        xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "           , 0 AS 登録区分 "
        If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
            OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
            xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
            xSql = xSql & "           ,M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
        End If
        xSql = xSql & "    FROM M_ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "    INNER JOIN M_発注分類 "
        xSql = xSql & "        ON M_ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_発注分類.企業CD"
        xSql = xSql & "       AND M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD     = M_発注分類.店舗CD"
        xSql = xSql & "       AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD "
        If apintHacchuBunrui_NotIncludedFlg = 1 Then
            '<< 「いずれの発注分類にも含まれない」を選択時は発注分類の使用開始日、使用終了日を加味 >>
            xSql = xSql & "   AND M_発注分類.[使用開始日] <= ?"
            Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)   '使用開始日…Varchar(10)
            xSql = xSql & "   AND M_発注分類.[使用終了日] >= ?"
            Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
        End If
        '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
        xSql = xSql & "       AND ( M_発注分類.[使用区分] = 0 OR M_発注分類.[使用区分] = 2 ) "
        xSql = xSql & "    UNION "
        xSql = xSql & "    SELECT  M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
        xSql = xSql & "           ,M_店舗.店舗CD "
        xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
        xSql = xSql & "           , 1 AS 登録区分 "
        If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
            OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
            xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD "
            xSql = xSql & "           ,M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
        End If
        xSql = xSql & "    FROM M_業態ｵｰﾀﾞﾌﾞｯｸ "
        xSql = xSql & "    INNER JOIN M_店舗"
        xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗.企業CD"
        xSql = xSql & "       AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_店舗.業態CD"
        xSql = xSql & "    INNER JOIN M_業態発注分類 "
        xSql = xSql & "        ON M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD     = M_業態発注分類.企業CD"
        xSql = xSql & "       AND M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD     = M_業態発注分類.業態CD"
        xSql = xSql & "       AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD "
        If apintHacchuBunrui_NotIncludedFlg = 1 Then
            '<< 「いずれの発注分類にも含まれない」を選択時は発注分類の使用開始日、使用終了日を加味 >>
            xSql = xSql & "   AND M_業態発注分類.[使用開始日] <= ?"
            Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateTo, 10)   '使用開始日…Varchar(10)
            xSql = xSql & "   AND M_業態発注分類.[使用終了日] >= ?"
            Call xParameterList.AddVarchar(vstrHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
        End If
        '<< 使用区分が0or2(0:在庫・発注で表示,2:在庫でのみ表示)のものに絞り込む >>
        xSql = xSql & "       AND ( M_業態発注分類.[使用区分] = 0 OR M_業態発注分類.[使用区分] = 2 ) "
        xSql = xSql & "    ) AS VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ "
        xSql = xSql & "    ON  VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.企業CD = TMP_在庫F.[企業CD] "
        xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.店舗CD = TMP_在庫F.[店舗CD]  "
        xSql = xSql & "    AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.食材CD = TMP_在庫F.[企業食材CD] "
    End If
    
    xSql = xSql & "    LEFT JOIN M_部門 "
    xSql = xSql & "    ON  M_部門.企業CD = TMP_在庫F.[企業CD] "
    xSql = xSql & "    AND M_部門.店舗CD = TMP_在庫F.[店舗CD]  "
    xSql = xSql & "    AND M_部門.部門CD = TMP_在庫F.[部門CD]  "
    
    If( vTempBumonHacchuBunruiControlFlg = 1 )Then
        xSql = xSql & "    LEFT JOIN M_部門発注分類選択 "
        xSql = xSql & "    ON  M_部門発注分類選択.企業CD = TMP_在庫F.[企業CD]  "
        xSql = xSql & "    AND M_部門発注分類選択.店舗CD = TMP_在庫F.[店舗CD]  "
        xSql = xSql & "    AND M_部門発注分類選択.部門CD = TMP_在庫F.[部門CD]  "
        If (apintShuturyokuTanni = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU) _
            OR ( apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" )Then
            xSql = xSql & "    AND M_部門発注分類選択.発注分類CD = VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.[発注分類CD]  "
        End If
        xSql = xSql & "    AND M_部門発注分類選択.業店判断ﾌﾗｸﾞ "
        xSql = xSql & "            = ( CASE WHEN VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
        xSql = xSql & "                     THEN 1 "
        xSql = xSql & "                     ELSE 0 END ) "
    End If
    
    xSql = xSql & "    LEFT JOIN M_大分類 "
    xSql = xSql & "    ON  M_大分類.企業CD = TMP_企業店舗食材一覧.[企業CD] "
    xSql = xSql & "    AND M_大分類.大分類CD = TMP_企業店舗食材一覧.[大分類CD]  "
    
    xSql = xSql & "    LEFT JOIN M_中分類 "
    xSql = xSql & "    ON  M_中分類.企業CD = TMP_企業店舗食材一覧.[企業CD] "
    xSql = xSql & "    AND M_中分類.大分類CD = TMP_企業店舗食材一覧.[大分類CD]  "
    xSql = xSql & "    AND M_中分類.中分類CD = TMP_企業店舗食材一覧.[中分類CD]  "
    
    xSql = xSql & "    LEFT JOIN M_単位 "
    xSql = xSql & "    ON  M_単位.単位CD = "
    xSql = xSql & "      CASE WHEN TMP_企業店舗食材一覧.半製品区分 = 0 "
    xSql = xSql & "        THEN TMP_企業店舗食材一覧.[単価単位] "
    xSql = xSql & "        ELSE TMP_企業店舗食材一覧.本部在庫単位 END "
    
    xSql = xSql & "    WHERE "
    xSql = xSql & "          TMP_在庫F.企業CD = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '【企業CD】                ,numeric(8,0)
    
    If apblnIsTenpo Then
    '店舗ログイン時は、条件を追加
        xSql = xSql & "  AND TMP_在庫F.店舗CD = ? "
        Call xParameterList.AddNumeric(apintLogonTenpoCd, 4, 0)     '【店舗CD】(店舗ﾛｸﾞｲﾝ時)   ,numeric(4,0)
    End If
    
    xSql = xSql & "      AND TMP_在庫F.年月 = ? "
    Call xParameterList.AddVarchar(vTanaoroshiJisshiGatsudo, 7)     '【検索部．棚卸実施月度】  ,varchar(7)
    
    If( apintBumonCd <> 0 )Then
        If( apintBumonCd = -1 )Then
            xSql = xSql & "   AND TMP_在庫F.部門CD = 0 "
        Else
            xSql = xSql & "   AND TMP_在庫F.部門CD = ? "
            Call xParameterList.AddNumeric(apintBumonCd, 4, 0)      '【検索部．選択部門CD】    ,numeric(4,0)
        End If
    End If
    
    If( apintDaiBunrui <> 0 )Then
        xSql = xSql & "   AND TMP_企業店舗食材一覧.大分類CD = ? "
        Call xParameterList.AddNumeric(apintDaiBunrui, 4, 0)        '【検索部．大分類CD】      ,numeric(4,0)
    End If
    
    If( apintChuBunrui <> 0 )Then
        xSql = xSql & "   AND TMP_企業店舗食材一覧.中分類CD = ? "
        Call xParameterList.AddNumeric(apintChuBunrui, 4, 0)        '【検索部．中分類CD】      ,numeric(4,0)
    End If
    
    If apintHyojijun <> P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU AND Left(apstrHacchuBunrui,1) <> "0" Then
        
        If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" OR apintHacchuBunrui_NotIncludedFlg = 1 )Then
            xSql = xSql & "  AND ( "

            '店舗発注分類が含まれていた場合の条件指定
            If( apstrHacchuBunrui_tenpo <> "" )Then
                For xIdx = 0 to UBound(Split(apstrHacchuBunrui_tenpo,","))
                    If( xIdx = 0 )Then
                        xSql = xSql & "   ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
                    Else
                        xSql = xSql & "  , ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_tenpo,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
                    End If
                Next
                xSql = xSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 0 "
                
                '発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
                If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
                    xSql = xSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
                End If
                xSql = xSql & " ) "
            End If
            
            '業態発注分類が含まれていた場合の条件指定
            If( apstrHacchuBunrui_gyotai <> "" )Then
                For xIdx = 0 to UBound(Split(apstrHacchuBunrui_gyotai,","))
                    If( xIdx = 0 )Then
                        If( apstrHacchuBunrui_tenpo <> "" )Then
                            xSql = xSql & " OR "
                        End If
                        xSql = xSql & "  ( VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IN ( ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD  ,numeric(4,0)
                    Else
                        xSql = xSql & "  , ? "
                        Call xParameterList.AddNumeric(Split(apstrHacchuBunrui_gyotai,",")(xIdx), 4, 0)   '発注分類CD   ,numeric(4,0)
                    End If
                Next
                xSql = xSql & " ) AND VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.登録区分 = 1 "
                
                '発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
                If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
                    xSql = xSql & "  AND M_部門発注分類選択.部門CD IS NOT NULL "
                End If
                xSql = xSql & " ) "
            End If
            
            '「いずれの発注分類にも含まれない食材」が選択されていた場合の条件指定
            If( apintHacchuBunrui_NotIncludedFlg = 1 )Then
                If( apstrHacchuBunrui_tenpo <> "" OR apstrHacchuBunrui_gyotai <> "" )Then
                    xSql = xSql & " OR "
                End If
                xSql = xSql & "  (VM_店舗ｵｰﾀﾞｰﾌﾞｯｸ.発注分類CD IS NULL "
                
                '発注分類表示制御使用ﾌﾗｸﾞ_部門が１で、部門指定が"選択なし"でも"未設定"でもない場合は、M_部門発注分類選択に登録されている部門が対象になる
                If( vTempBumonHacchuBunruiControlFlg = 1 AND apintBumonCd <> 0 AND apintBumonCd <> -1 )Then
                    xSql = xSql & "  OR M_部門発注分類選択.部門CD IS NOT NULL "
                End If
                xSql = xSql & "   )  "
            End If
        
            xSql = xSql & "  ) "
        End If
    End If
    
    '◇G_棚卸Fに存在しないデータのみ取得
    xSql = xSql & "  AND NOT EXISTS ( "
    xSql = xSql & "           SELECT  *  FROM  G_棚卸F "
    xSql = xSql & "            WHERE  企業CD = TMP_在庫F.企業CD "
    xSql = xSql & "              AND  年月日 = ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "              AND  店舗CD = TMP_在庫F.店舗CD "
    xSql = xSql & "              AND  部門CD = TMP_在庫F.部門CD "
    xSql = xSql & "              AND  企業食材CD = TMP_在庫F.企業食材CD "
    xSql = xSql & "      AND TMP_在庫F.年月 = ?  "
    Call xParameterList.AddVarchar(vTanaoroshiJisshiGatsudo, 7)     '【検索部．棚卸実施月度】  ,varchar(7)
    xSql = xSql & "  ) "
    
    '◇かつG_棚卸Fに部門としては存在するデータのみ取得(月末ﾌﾗｸﾞ=1の場合を除く)
    If( vintKigyoGetumatuFlg <> 1 )Then
        xSql = xSql & "  AND EXISTS ( "
        xSql = xSql & "           SELECT  *  FROM  G_棚卸F "
        xSql = xSql & "            WHERE  企業CD = TMP_在庫F.企業CD "
        xSql = xSql & "              AND  年月日 = ? "
        Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
        xSql = xSql & "              AND  店舗CD = TMP_在庫F.店舗CD "
        xSql = xSql & "              AND  部門CD = TMP_在庫F.部門CD "
        xSql = xSql & "      AND TMP_在庫F.年月 = ?  "
        Call xParameterList.AddVarchar(vTanaoroshiJisshiGatsudo, 7)     '【検索部．棚卸実施月度】  ,varchar(7)
        xSql = xSql & "  ) "
    End If
    
    '◇在庫棚卸用食材終了日<検索部.棚卸実施日 かつ 理論値<=0 は取得しない
    xSql = xSql & " AND ( TMP_企業店舗食材一覧.取扱終了日_在庫 >= ?   OR 棚卸数 > 0 ) "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    
    '◇半製品区分による絞り込み
    If vstrHanseihinKubun <> "" Then
        xSql = xSql & " AND TMP_企業店舗食材一覧.半製品区分 = " & vstrHanseihinKubun
    End If
    
    xSql = xSql & " GROUP BY "
    xSql = xSql & "        [TMP_在庫F].[企業CD]"
    
    If( vstrItemKigyoCD_L <> "NULL" )Then
        xSql = xSql & "      , " & vstrItemKigyoCD_L 
    End If
    
    If( vstrItemKigyoNM_L <> "NULL" )Then
        xSql = xSql & "      , " & vstrItemKigyoNM_L 
    End If
    
    If( apintFcMode = G_CON_FC_MODE_SVR )Then
        xSql = xSql & "      , WK_企業_R.企業略称 "
    End If
    
    If( vstrItemKigyoDisp_R <> "NULL" )Then
        xSql = xSql & "      , " & vstrItemKigyoDisp_R 
    End If
    
    xSql = xSql & "      , [TMP_在庫F].[店舗CD]"
    
    If( vstrItemTenpoNM <> "NULL" )Then
        xSql = xSql & "      , " & vstrItemTenpoNM 
    End If
    
    xSql = xSql & "      , [TMP_在庫F].[部門CD]"
    xSql = xSql & "      , CASE"
    xSql = xSql & "        WHEN [TMP_在庫F].[部門CD] <> 0"
    xSql = xSql & "        THEN M_部門.[部門名称]"
    xSql = xSql & "        ELSE '未設定'"
    xSql = xSql & "        END"
    xSql = xSql & "      , [TMP_在庫F].[企業食材CD]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[企業食材名称]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[規格]"
    If apintHyojijun = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU Then
        xSql = xSql & "      ,TMP_企業店舗食材一覧.[大分類CD]"
        xSql = xSql & "      ,              ISNULL([大分類名称], '未設定')"
        xSql = xSql & "      ,TMP_企業店舗食材一覧.[中分類CD]"
        xSql = xSql & "      ,              ISNULL([中分類名称], '未設定')"
    End If
    xSql = xSql & "      , CASE WHEN TMP_企業店舗食材一覧.半製品区分 = 0 "
    xSql = xSql & "        THEN TMP_企業店舗食材一覧.[単価単位] "
    xSql = xSql & "        ELSE TMP_企業店舗食材一覧.本部在庫単位 END "
    xSql = xSql & "      , M_単位.[単位名称]"
    xSql = xSql & "      , 棚卸数"
    xSql = xSql & "      , 前月末棚卸数"
    
    'マスタ単価使用の際は、SELECTのCASE文中に出てきた項目についてもGROUP化を行う
    If( vTempTankaCalcKubun = P_CON_TANKA_CALC_MASTER )Then
        xSql = xSql & ", 新振替単価"
        xSql = xSql & ", 新振替単価適用区分"
        xSql = xSql & ", 店舗売価"
        xSql = xSql & ", 振替単価"
        xSql = xSql & ", 振替単価適用区分"
        xSql = xSql & ", 新振替単価開始日"
        xSql = xSql & ", 配送部門CD"
        xSql = xSql & ", 新半製品原価"
        xSql = xSql & ", 新振替単価適用区分"
        xSql = xSql & ", 半製品原価"
        xSql = xSql & ", 新半製品開始日"
        xSql = xSql & ", 半製品区分"
    Else
        xSql = xSql & "      , " & vStrRironchiTanaoroshiTanka
    End If
    xSql = xSql & "      , TMP_最終棚卸日.[最終棚卸日] "

    xSql = xSql & "      , TMP_企業店舗食材一覧.[新消費税区分開始日]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[消費税区分]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[新消費税区分]"
    xSql = xSql & "      , TMP_企業店舗食材一覧.[消費税率区分]"
    xSql = xSql & "      , M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分]"
    xSql = xSql & "      , M_企業仕入先.[消費税端数処理区分]"
    
    xParameterList.CommandTimeout = 120 'タイムアウト時間延長
    
    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT( IN)")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT",xSql,xParameterList)
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - SUCCESS")
    
    xParameterList.Clear()
    
    
    '食材⇒半製品の順でこの関数をコールする場合、以降の処理は最後のみ実行すればよいので、食材が処理対象の時はここで処理終了
    If vstrHanseihinKubun = "0" Then
        afCreateSVGTanaoroshiItiranhyo2014_Rironchi = True
        Exit Function
    End If
    
    
    xSql = ""
    xSql = xSql & "INSERT"
    xSql = xSql & " INTO [WG_棚卸一覧食材2015] ("
    xSql = xSql & "   [作成日時]"
    xSql = xSql & "   , [AspitID]"
    xSql = xSql & "   , [企業CD]"
    xSql = xSql & "   , [店舗CD]"
    xSql = xSql & "   , [部門CD]"
    xSql = xSql & "   , [企業食材CD]"
    xSql = xSql & "   , [最終棚卸日]"
    xSql = xSql & " )"
    xSql = xSql & " SELECT"
    xSql = xSql & "   [作成日時]"
    xSql = xSql & "   , [AspitID]"
    xSql = xSql & "   , [企業CD]"
    xSql = xSql & "   , [店舗CD]"
    xSql = xSql & "   , [部門CD]"
    xSql = xSql & "   , [企業食材CD]"
    xSql = xSql & "   , ISNULL(MIN([最終棚卸日]), ?) AS 最終棚卸日"
    Call xParameterList.AddVarchar(vStrShimeYMD, 10)             '締年月日   ,varchar(10)
    xSql = xSql & " FROM"
    xSql = xSql & "   SVG_棚卸一覧表2015"
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[理論値ﾌﾗｸﾞ] = 1 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & " GROUP BY"
    xSql = xSql & "   [作成日時]"
    xSql = xSql & "   , [AspitID]"
    xSql = xSql & "   , [企業CD]"
    xSql = xSql & "   , [店舗CD]"
    xSql = xSql & "   , [部門CD]"
    xSql = xSql & "   , [発注分類CD]"
    xSql = xSql & "   , [企業食材CD]"

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT( IN)")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT",xSql,xParameterList)
    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- INSERT(OUT) - SUCCESS")
    
    xParameterList.Clear()

    
    '-----------------------
    '-------- 仕入----------
    '-----------------------
    xSql = ""
    xSql = xSql & "   SELECT  "
    xSql = xsql & "      S_仕入伝票HF.[企業CD] "
    xSql = xSql & "     ,S_仕入伝票HF.[店舗CD] "
    xSql = xSql & "     ,S_仕入伝票HF.[部門CD] "
    xSql = xSql & "     ,S_仕入伝票MF.[企業食材CD] "
    xSql = xSql & "     ,SUM(ISNULL(CASE WHEN  S_仕入伝票HF.伝票区分 = 0 "
    xSql = xSql & "                      THEN  S_仕入伝票MF.仕入数量 "
    xSql = xSql & "                      ELSE -S_仕入伝票MF.仕入数量 END ,0))  AS 仕入数量 "
    xSql = xSql & "  INTO #一時テーブル "
    xSql = xSql & "   FROM S_仕入伝票HF WITH(NOLOCK) "
    xSql = xSql & "   INNER JOIN S_仕入伝票MF WITH(NOLOCK)"
    xSql = xSql & "           ON ( S_仕入伝票MF.企業CD       = S_仕入伝票HF.[企業CD] "
    xSql = xSql & "          AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.[企業伝票番号] ) "   
    
    xSql = xSql & "  WHERE S_仕入伝票HF.[企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND S_仕入伝票HF.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql &        ")"    
    xSql = xSql & "   AND S_仕入伝票HF.精算仕入日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
     
    xSql = xSql & "    AND EXISTS "
    xSql = xSql & "      ( SELECT * "
    xSql = xSql & "          FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = S_仕入伝票HF.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = S_仕入伝票HF.店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = S_仕入伝票HF.部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = S_仕入伝票MF.企業食材CD "
    xSql = xSql & "        AND S_仕入伝票HF.精算仕入日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND S_仕入伝票HF.精算仕入日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "      ) "

    If( vTempKeihiCheckKubun = 0 )Then
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "      ( "
        xSql = xSql & "          SELECT * "
        xSql = xSql & "            FROM [M_科目] WITH (NOLOCK)"
        xSql = xSql & "          WHERE "
        xSql = xSql & "                [M_科目].[企業CD] = S_仕入伝票HF.[企業CD]"
        xSql = xSql & "            AND [M_科目].[科目CD] = S_仕入伝票HF.[科目CD]"
        xSql = xSql & "            AND [M_科目].[経費区分] <> 1"
        xSql = xSql & "       ) "
    End If
    
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      S_仕入伝票HF.企業CD"
    xSql = xSql & "      , S_仕入伝票HF.店舗CD"
    xSql = xSql & "      , S_仕入伝票HF.部門CD"
    xSql = xSql & "      , S_仕入伝票MF.企業食材CD"
    xSql = xSql & ";" 
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 + 理論値tbl.仕入数量 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 + (理論値tbl.仕入数量 * 棚卸単価) "
    xSql = xSql & " FROM #一時テーブル 理論値tbl "   
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD "
    xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - SHIIRE")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(仕入数量) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SHIIRE - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SHIIRE - SUCCESS")

    xParameterList.Clear()
    
    
    '-----------------------
    '------ 生産入庫 -------
    '-----------------------
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 + 生産入庫 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 + (生産入庫 * 棚卸単価) "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT  "
    xSql = xsql & "      G_生産入庫F.[企業CD] "
    xSql = xSql & "     ,G_生産入庫F.[店舗CD] "
    xSql = xSql & "     ,G_生産入庫F.[部門CD] "
    xSql = xSql & "     ,G_生産入庫F.[企業食材CD] "
    xSql = xSql & "     ,SUM(ISNULL(  G_生産入庫F.入庫数量,0)) AS 生産入庫"
'    xSql = xSql & "   FROM G_生産入庫F  "
    
    xSql = xSql & "   FROM (SELECT * FROM G_生産入庫F WITH(NOLOCK) WHERE G_生産入庫F.[企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_生産入庫F.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql &        ")"    
    xSql = xSql & "   AND G_生産入庫F.生産日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql &     ") AS G_生産入庫F"   
 
   xSql = xSql & "    WHERE EXISTS "
    xSql = xSql & "       ( SELECT * "
    xSql = xSql & "           FROM WG_棚卸一覧食材2015  WITH(NOLOCK)"
    xSql = xSql & "          WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "            AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "            AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = G_生産入庫F.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = G_生産入庫F.店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = G_生産入庫F.部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = G_生産入庫F.企業食材CD "
    xSql = xSql & "        AND G_生産入庫F.生産日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND G_生産入庫F.生産日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "        ) "
    
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      G_生産入庫F.企業CD"
    xSql = xSql & "      , G_生産入庫F.店舗CD"
    xSql = xSql & "      , G_生産入庫F.部門CD"
    xSql = xSql & "      , G_生産入庫F.企業食材CD"
    xSql = xSql & "  ) 理論値tbl "
    
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - SEISAN_NYUKO")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(生産入庫) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SEISAN_NYUKO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SEISAN_NYUKO - SUCCESS")
    
    
    
    xParameterList.Clear()
    '-----------------------
    '------   出庫  --------
    '-----------------------
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 - 出庫数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 - (出庫数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT   "
    xSql = xsql & "      G_出庫F.[企業CD] "
    xSql = xSql & "     ,G_出庫F.[店舗CD] "
    xSql = xSql & "     ,G_出庫F.[部門CD] "
    xSql = xSql & "     ,G_出庫F.[企業食材CD] "
    xSql = xSql & "     ,SUM(ISNULL(      G_出庫F.出庫数量,0)) AS 出庫数 "

'    xSql = xSql & "   FROM G_出庫F "

    xSql = xSql & "   FROM (SELECT * FROM G_出庫F WITH(NOLOCK) WHERE G_出庫F.[企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_出庫F.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql &        ")"    
    xSql = xSql & "   AND G_出庫F.出庫日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql &     ") AS G_出庫F"   

       xSql = xSql & "   INNER JOIN [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "          ON WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "         AND WG_棚卸一覧食材2015.[AspitID] = ? "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業CD     = G_出庫F.企業CD "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.店舗CD     = G_出庫F.店舗CD "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.部門CD     = G_出庫F.部門CD "
    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業食材CD = G_出庫F.企業食材CD "
    xSql = xSql & "         AND G_出庫F.出庫日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "         AND G_出庫F.出庫日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
'    xSql = xSql & "   WHERE EXISTS "
'    xSql = xSql & "     ( "
'    xSql = xSql & "      SELECT * "
'    xSql = xSql & "        FROM [WG_棚卸一覧食材2015] "
'    xSql = xSql & "       WHERE WG_棚卸一覧食材2015.[SESSIONID] = ?"
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.[作成日時] = ? "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.[ｻｰﾊﾞｰ名] = ?"
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.[企業CD] = ? "
'    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
'    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
'    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
'    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業CD     = G_出庫F.企業CD "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.店舗CD     = G_出庫F.店舗CD "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.部門CD     = G_出庫F.部門CD "
'    xSql = xSql & "         AND WG_棚卸一覧食材2015.企業食材CD = G_出庫F.企業食材CD "
'    xSql = xSql & "         AND G_出庫F.出庫日 > WG_棚卸一覧食材2015.最終棚卸日 "
'    xSql = xSql & "         AND G_出庫F.出庫日 <= ? "
'    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
'    xSql = xSql & "      ) "
    xSql = xSql & "    GROUP BY "
    xSql = xsql & "       G_出庫F.[企業CD]"
    xSql = xSql & "      ,G_出庫F.[店舗CD]"
    xSql = xSql & "      ,G_出庫F.[部門CD]"
    xSql = xSql & "      ,G_出庫F.[企業食材CD]"    
    xSql = xSql & "   ) 理論値tbl "

    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - SYUKKO ")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(出庫) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SYUKKO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - SYUKKO - SUCCESS")
    
    
    '-----------------------
    '------ 振替入庫数 -----
    '-----------------------
    
    xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 + 振替入数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 + (振替入数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT  "
    xSql = xsql & "      TMP_振替入庫.[企業CD] "
    xSql = xSql & "     ,TMP_振替入庫.[振替先店舗CD] "
    xSql = xSql & "     ,TMP_振替入庫.[振替先部門CD] "
    xSql = xSql & "     ,TMP_振替入庫.[企業食材CD] "
    xSql = xSql & "     ,SUM(ISNULL(TMP_振替入庫.振替数量,0)) AS 振替入数 "
'    xSql = xSql & "   FROM G_振替F AS TMP_振替入庫 "

    xSql = xSql & "   FROM (SELECT * FROM G_振替F WITH(NOLOCK) WHERE G_振替F.[企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_振替F.振替先店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql &        ")"    
    xSql = xSql & "   AND G_振替F.振替日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql &     ") AS TMP_振替入庫"   
    
    xSql = xSql & "   WHERE EXISTS "
    xSql = xSql & "      ( SELECT * "
    xSql = xSql & "          FROM [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = TMP_振替入庫.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = TMP_振替入庫.振替先店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = TMP_振替入庫.振替先部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = TMP_振替入庫.企業食材CD "
    xSql = xSql & "        AND TMP_振替入庫.振替日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND TMP_振替入庫.振替日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "      ) "

    If( vTempKeihiCheckKubun = 0 )Then
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "      ("
        xSql = xSql & "          SELECT * "
        xSql = xSql & "            FROM M_企業食材 WITH (NOLOCK) "
        xSql = xSql & "            LEFT JOIN S_振替伝票HF WITH (NOLOCK)"
        xSql = xSql & "                   ON TMP_振替入庫.企業CD       = S_振替伝票HF.企業CD "
        xSql = xSql & "                  AND TMP_振替入庫.振替伝票番号 = S_振替伝票HF.振替伝票番号 "
        xSql = xSql & "            LEFT JOIN VM_食材分類別科目 "
        xSql = xSql & "                   ON VM_食材分類別科目.企業CD   = S_振替伝票HF.企業CD "
        xSql = xSql & "                  AND VM_食材分類別科目.店舗CD   = S_振替伝票HF.振替元店舗CD "
        xSql = xSql & "                  AND VM_食材分類別科目.部門CD   = S_振替伝票HF.振替元部門CD "
        xSql = xSql & "                  AND VM_食材分類別科目.大分類CD = M_企業食材.大分類CD "
        xSql = xSql & "                  AND VM_食材分類別科目.中分類CD = M_企業食材.中分類CD "
        xSql = xSql & "            LEFT JOIN [M_大分類] WITH(NOLOCK)"
        xSql = xSql & "                   ON [M_企業食材].企業CD = [M_大分類].企業CD"
        xSql = xSql & "                  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
        xSql = xSql & "            LEFT JOIN M_科目 WITH(NOLOCK) "
        xSql = xSql & "                   ON M_科目.企業CD = M_企業食材.企業CD "
        xSql = xSql & "                  AND CASE WHEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替入庫.科目CD) <> 0 "
        xSql = xSql & "                           THEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替入庫.科目CD) "
        xSql = xSql & "                           ELSE ISNULL([VM_食材分類別科目].[科目CD],M_大分類.科目CD) "
        xSql = xSql & "                           END = M_科目.科目CD "
        xSql = xSql & "          WHERE [M_科目].[経費区分] <> 1"
        xSql = xSql & "            AND TMP_振替入庫.企業CD =  M_企業食材.企業CD "
        xSql = xSql & "            AND TMP_振替入庫.企業食材CD = M_企業食材.企業食材CD "
        xSql = xSql & "       ) "
     End If

    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      TMP_振替入庫.企業CD"
    xSql = xSql & "      , TMP_振替入庫.振替先店舗CD"
    xSql = xSql & "      , TMP_振替入庫.振替先部門CD"
    xSql = xSql & "      , TMP_振替入庫.企業食材CD"
    
    xSql = xSql & "  ) 理論値tbl "
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "   AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.振替先店舗CD"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.振替先部門CD"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - FURIKAE_NYUKO ")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(振替入庫数) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_NYUKO - FAILED ")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_NYUKO - SUCCESS ")

    '-----------------------
    '------ 振替出庫数 -----
    '-----------------------
    xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 - 振替出庫数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 - (振替出庫数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT  "
    xSql = xsql & "      TMP_振替出庫.[企業CD] "
    xSql = xSql & "     ,TMP_振替出庫.[振替元店舗CD] "
    xSql = xSql & "     ,TMP_振替出庫.[振替元部門CD] "
    xSql = xSql & "     ,TMP_振替出庫.[企業食材CD] "
    xSql = xSql & "     ,SUM(ISNULL(TMP_振替出庫.振替数量,0)) AS 振替出庫数 "
'    xSql = xSql & "   FROM G_振替F AS TMP_振替出庫 "

    xSql = xSql & "   FROM (SELECT * FROM G_振替F WITH(NOLOCK) WHERE G_振替F.[企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_振替F.振替元店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql &        ")"
    xSql = xSql & "   AND G_振替F.振替日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql &     ") AS TMP_振替出庫"   

    xSql = xSql & "   WHERE EXISTS "
    xSql = xSql & "      ( SELECT * "
    xSql = xSql & "          FROM [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = TMP_振替出庫.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = TMP_振替出庫.振替元店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = TMP_振替出庫.振替元部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = TMP_振替出庫.企業食材CD "
    xSql = xSql & "        AND TMP_振替出庫.振替日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND TMP_振替出庫.振替日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql & "      ) "
    
    If( vTempKeihiCheckKubun = 0 )Then
        xSql = xSql & "    AND EXISTS "
        xSql = xSql & "      ("
        xSql = xSql & "          SELECT * "
        xSql = xSql & "            FROM M_企業食材 WITH (NOLOCK) "
        xSql = xSql & "            LEFT JOIN S_振替伝票HF WITH (NOLOCK)  "
        xSql = xSql & "                   ON TMP_振替出庫.企業CD       = S_振替伝票HF.企業CD "
        xSql = xSql & "                  AND TMP_振替出庫.振替伝票番号 = S_振替伝票HF.振替伝票番号 "
        xSql = xSql & "            LEFT JOIN VM_食材分類別科目 "
        xSql = xSql & "                   ON VM_食材分類別科目.企業CD   = S_振替伝票HF.企業CD "
        xSql = xSql & "                  AND VM_食材分類別科目.店舗CD   = S_振替伝票HF.振替元店舗CD "
        xSql = xSql & "                  AND VM_食材分類別科目.部門CD   = S_振替伝票HF.振替元部門CD "
        xSql = xSql & "                  AND VM_食材分類別科目.大分類CD = M_企業食材.大分類CD "
        xSql = xSql & "                  AND VM_食材分類別科目.中分類CD = M_企業食材.中分類CD "
        xSql = xSql & "            LEFT JOIN [M_大分類] WITH(NOLOCK)"
        xSql = xSql & "                   ON [M_企業食材].企業CD = [M_大分類].企業CD"
        xSql = xSql & "                  AND [M_企業食材].大分類CD = [M_大分類].大分類CD"
        xSql = xSql & "            LEFT JOIN M_科目  WITH(NOLOCK)"
        xSql = xSql & "                   ON M_科目.企業CD = M_企業食材.企業CD "
        xSql = xSql & "                  AND CASE WHEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替出庫.科目CD) <> 0 "
        xSql = xSql & "                           THEN IsNull(S_振替伝票HF.振替元科目CD, TMP_振替出庫.科目CD) "
        xSql = xSql & "                           ELSE ISNULL([VM_食材分類別科目].[科目CD],M_大分類.科目CD) "
        xSql = xSql & "                           END = M_科目.科目CD "
        xSql = xSql & "          WHERE [M_科目].[経費区分] <> 1"
        xSql = xSql & "            AND TMP_振替出庫.企業CD =  M_企業食材.企業CD "
        xSql = xSql & "            AND TMP_振替出庫.企業食材CD = M_企業食材.企業食材CD "
        xSql = xSql & "       ) "
     End If
    
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      TMP_振替出庫.企業CD"
    xSql = xSql & "      , TMP_振替出庫.振替元店舗CD"
    xSql = xSql & "      , TMP_振替出庫.振替元部門CD"
    xSql = xSql & "      , TMP_振替出庫.企業食材CD"

    xSql = xSql & "  ) 理論値tbl "
    
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.振替元店舗CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.振替元部門CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "
    
    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - FURIKAE_SYUKKO ")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(振替出庫) UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_SYUKKO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - FURIKAE_SYUKKO - SUCCESS")
    

    '-----------------------
    '------   廃棄数  ------
    '-----------------------
    xParameterList.Clear()
    
    xSql = ""
    xSql = xSql & " UPDATE SVG_棚卸一覧表2015 "
    xSql = xSql & " SET 棚卸数 = 棚卸数 - 廃棄数 "
    xSql = xsql & "   , 棚卸金額 = 棚卸金額 - (廃棄数 * 棚卸単価) "
    xSql = xSql & " FROM ( "
    xSql = xSql & "   SELECT  "
    xSql = xsql & "      G_食材廃棄F.[企業CD] "
    xSql = xSql & "     ,G_食材廃棄F.[店舗CD] "
    xSql = xSql & "     ,G_食材廃棄F.[部門CD] "
    xSql = xSql & "     ,G_食材廃棄F.[企業食材CD] "
    xSql = xSql & "     ,SUM(ISNULL(  G_食材廃棄F.廃棄数量,0)) AS 廃棄数 "
'    xSql = xSql & "   FROM G_食材廃棄F "

    xSql = xSql & "   FROM (SELECT * FROM G_食材廃棄F WITH(NOLOCK) WHERE G_食材廃棄F.[企業CD] = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)

    xSql = xSql & "   AND G_食材廃棄F.店舗CD IN ("
    xSql = xSql &        " SELECT 店舗CD "
    xSql = xSql &        " FROM [WG_棚卸一覧食材2015] WITH(NOLOCK) "
    xSql = xSql &        " WHERE WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql &        "  AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql &        ")"    
    xSql = xSql & "   AND G_食材廃棄F.廃棄日 BETWEEN ? AND ?" 
    Call xParameterList.AddVarchar(xFromDate, 10)  '棚卸実施日-2ヵ月 ,varchar(10)
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
    xSql = xSql &     ") AS G_食材廃棄F"   

    xSql = xSql & "  INNER JOIN [WG_棚卸一覧食材2015]  WITH(NOLOCK)"
    xSql = xSql & "           ON WG_棚卸一覧食材2015.[作成日時] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[AspitID] = ?"
    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = G_食材廃棄F.企業CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = G_食材廃棄F.店舗CD "
    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = G_食材廃棄F.部門CD "
    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = G_食材廃棄F.企業食材CD "
    xSql = xSql & "        AND G_食材廃棄F.廃棄日 > WG_棚卸一覧食材2015.最終棚卸日 "
    xSql = xSql & "        AND G_食材廃棄F.廃棄日 <= ? "
    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)

'    xSql = xSql & "    WHERE EXISTS "
'    xSql = xSql & "      ( SELECT * "
'    xSql = xSql & "          FROM [WG_棚卸一覧食材2015] "
'    xSql = xSql & "        WHERE WG_棚卸一覧食材2015.[SESSIONID] = ?"
'    xSql = xSql & "          AND WG_棚卸一覧食材2015.[作成日時] = ?"
'    xSql = xSql & "          AND WG_棚卸一覧食材2015.[ｻｰﾊﾞｰ名] = ?"
'    xSql = xSql & "          AND WG_棚卸一覧食材2015.[企業CD] = ? "
'    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
'    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
'    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
'    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
'    xSql = xSql & "        AND WG_棚卸一覧食材2015.[企業CD]     = G_食材廃棄F.企業CD "
'    xSql = xSql & "        AND WG_棚卸一覧食材2015.[店舗CD]     = G_食材廃棄F.店舗CD "
'    xSql = xSql & "        AND WG_棚卸一覧食材2015.[部門CD]     = G_食材廃棄F.部門CD "
'    xSql = xsql & "        AND WG_棚卸一覧食材2015.[企業食材CD] = G_食材廃棄F.企業食材CD "
'    xSql = xSql & "        AND G_食材廃棄F.廃棄日 > WG_棚卸一覧食材2015.最終棚卸日 "
'    xSql = xSql & "        AND G_食材廃棄F.廃棄日 <= ? "
'    Call xParameterList.AddVarchar(apstrdateTanaoroshiDate, 10)  '棚卸実施日 ,varchar(10)
'    xSql = xSql & "      ) "

    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      G_食材廃棄F.企業CD"
    xSql = xSql & "      , G_食材廃棄F.店舗CD"
    xSql = xSql & "      , G_食材廃棄F.部門CD"
    xSql = xSql & "      , G_食材廃棄F.企業食材CD"
    xSql = xSql & "  ) 理論値tbl "
    
    xSql = xSql & " WHERE SVG_棚卸一覧表2015.[作成日時] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[AspitID] = ?"
    xSql = xSql & "   AND SVG_棚卸一覧表2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)                  '企業CD  , numeric(8,0)
    xSql = xSql & "  AND SVG_棚卸一覧表2015.店舗CD = 理論値tbl.店舗CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.部門CD = 理論値tbl.部門CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.企業食材CD = 理論値tbl.企業食材CD"
    xSql = xSql & "  AND SVG_棚卸一覧表2015.理論値ﾌﾗｸﾞ = 1 "

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE( IN) - HAIKI ")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE",xSql,xParameterList)
    '理論値足し込み(廃棄数) UPDATE実行

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - HAIKI - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- UPDATE(OUT) - HAIKI - SUCCESS")
    
    
    xParameterList.Clear()
    xSql = ""
    xSql = xSql & " DELETE SVG_棚卸一覧表2015 "
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)          'AspitID , nvarchar(60)
    xSql = xSql & "   AND [理論値ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "   AND [棚卸数] <= 0 "
    
    '理論値<=0のレコードについてDELETE実行
    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE( IN) - RIRONCHI_ZERO ")
    Call csSQLMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE",xSql,xParameterList)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCreateSVGTanaoroshiItiranhyo2014_Rironchi(default_vbsfunction.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE(OUT) - RIRONCHI_ZERO - FAILED")
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Set xObjArgument = Nothing
        Exit Function
    End If

    Call csMonitorLog("default_vbsfunction.asp", "  afCreateSVGTanaoroshiItiranhyo2014_Rironchi  -- DELETE(OUT) - RIRONCHI_ZERO - SUCCESS")
    
    Set xParameterList = Nothing
    Set xObjArgument = Nothing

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
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWBatchExecutionProgress(kensakuAjax_kick_zaikoTankaBatch.asp)")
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
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWBatchExecutionProgress(kensakuAjax_kick_zaikoTankaBatch.asp)")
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
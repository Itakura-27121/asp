<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../tgr470/const.asp"-->
<!--#INCLUDE FILE="../tgr470/default_vbsfunction.asp"-->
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

Dim apRequestDataMap        'POSTデータ格納

Dim aplngTenpoCd        'ﾛｸﾞｵﾝ店舗CD
Dim apstrSysDate        'システム日付(帳票作成日付)
Dim apintTenpoKbn       '店舗区分(0:店舗ログイン,1:本部ログイン)
Dim apstrKitenDay       '基点日


'■前画面入力値
'対象期間
Dim apintRdoKikan       '対象期間(0:月度, 1:日付範囲)
Dim apstrGatsudo        '月度
Dim apstrZenTanaDate    '前回棚卸日
Dim apstrKonTanaDate    '今回棚卸日
Dim apstrKikanFr        '対象期間FROM
Dim apstrKikanTo        '対象期間TO（※今回棚卸日に等しい）
Dim apstrTaishoKikan    '対象期間(表示用)

'企業・店舗
Dim aplngSelKigyo       '選択企業CD(0:選択無し その他:選択企業CD)
Dim apstrDispKigyoNm    '企業名称表示用
Dim apstrSelTenpo       '選択店舗INDEXのカンマ区切り文字列
Dim apstrArrTenpo       '選択店舗INDEX配列

'仕入先・大分類・中分類・食材コード・食材名称
Dim aplngSelShiire      '選択仕入先CD(0:選択無し その他:選択仕入先CD)
Dim aplngSelDaibunrui   '選択大分類CD(0:選択無し その他:選択大分類CD)
Dim aplngSelChubunrui   '選択中分類CD(0:選択無し その他:選択中分類CD)
Dim apintRdoShokuzai    '食材(0:値指定, 1:複数指定, 2:前方一致, 3:範囲指定)
Dim aplngShokuzaiCdF    '食材コードFROM
Dim aplngShokuzaiCdT    '食材コードTO
Dim aplngShokuzaiNm     '食材名称

'絞込条件・出力条件・出力明細・表示順
Dim apblnShowOnlyNotInput   '絞込条件（今回棚卸未入力の食材のみ表示）
Dim apblnShowOnlyInputted   '絞込条件（今回未入力の食材を含まない）
Dim apblnShowOnlyNumMinus   '絞込条件（使用数量がマイナスの食材のみ表示）
Dim apblnShowOnlyDiffTanka  '絞込条件（前回単価と今回単価の差が？？％より大きい食材のみ表示）
Dim apintNotInputDisplay    '未入力食材表示（未入力の食材を 1:未入力として表示, 2:理論値で表示）
Dim apintDiffRate           '絞込条件（単価差の基準パーセンテージ）
Dim apblnChkHaiki           '出力条件（入出庫数量から廃棄数量を差し引く）
Dim apblnOutputBumon        '出力明細（部門計を出力）
Dim apblnOutputDaiBunrui    '出力明細（大分類計を出力）
Dim apblnOutputChuBunrui    '出力明細（中分類計を出力）
Dim apblnOutputMeisai       '出力明細（食材明細を出力）
Dim apintRdoOrder           '表示順(0:食材コード, 1:使用量(金額), 2:回転数, 3:今回棚卸金額, 4:今回単価)
Dim apintDirection          '表示順(1:昇順, 2:降順)

'■処理判断フラグ関連
Dim apintDispMode       '表示モード【1:検索実行 2:プレビュー】
Dim apintWkCreate       'Wk作成ﾌﾗｸﾞ【0:作成しない 1:作成する】
Dim apintAddJyoken      '検索条件追加【0:店舗CDを追加しない/1:店舗CDを追加する】
Dim apintBumonMode      '検索条件追加【0:部門CDを追加しない/1:部門CDを追加する】

'■ページ遷移時Wk抽出条件
Dim apstrSelectSysDate  'Wk作成日時
Dim apstrSelectTenpoCd  '明細表示対象店舗CD
Dim apstrSelectBumonCd  '明細表示対象部門CD


'■税率関連マスタ値
Dim apcurOldStandardTaxRate     '旧消費税率
Dim apcurNewStandardTaxRate     '新消費税率
Dim apcurOldReducedTaxRate      '旧軽減税率
Dim apcurNewReducedTaxRate      '新軽減税率
Dim apstrNewTaxRateStartDate    '新消費税開始日

'■在庫コントロールマスタ値
Dim apintTankaTani              '単価単位使用区分(1:使用、2:使用(棚卸単位優先))
Dim apintKeihiKbn               '経費科目在庫計上区分(0:計上しない、1:計上する)
Dim apintTankaCalcKbn           '単価計算区分(0:最終仕入単価、1:月別総平均単価 2:マスタ単価)
Dim apintTankaCalcKbn_2         '単価計算区分2(0:部門単位、1:店舗単位)
Dim apintTankaCalcKbn_Detail    '単価計算区分詳細(0:設定無し 1～12:引継期間)
Dim apintTankaCalcKbn_Hanseihin '単価計算区分_半製品(1:食材の設定に準拠する、2:マスタ単価)
Dim apintTaxIncludedDisplay     '税込食材単価金額表示区分(1:税込のまま表示 2:税抜にして表示)
Dim apstrShimeYM                '締年月
Dim apblnIsShimeZumi            'True:在庫締済、False:在庫締前
Dim apblnIsShimeZumiZen         'True:在庫締済、False:在庫締前（前回棚卸日）
Dim aplngHacchuTaniUseKubun     '発注単位使用区分(0:使用しない 1:使用)
Dim aplngCookTaniUseKubun       '調理単位使用区分(0:使用しない 1:使用)

Dim apstrZaikoShimeYM_next_end  '在庫締め年月の翌月の月度終了日

'■明細データ
Dim apintResult
Dim aplngMeisaiCnt          '検索データ総数
Dim apstrMeisaiData()       '検索データ


'ループ処理用変数
Dim aparrKigyoLoopDataTbl       '企業CDﾙｰﾌﾟの配列
Dim aparrTenpoLoopDataTbl       '企業CDﾙｰﾌﾟで処理対象となる店舗CDの配列
Dim aparrKigyoLoopDataTbl_Flg   '企業CDﾙｰﾌﾟの配列(決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞの情報)
Dim apintKigyoCdLoopCnt         '企業CDﾙｰﾌﾟの件数


'■明細店舗セレクト
Dim apintTenpoCnt           '店舗件数
Dim apstrSelTenpoData()     '店舗セレクトボックス用データ

'■明細部門セレクト
Dim apintBumonCnt           '部門件数
Dim apstrSelBumonData()     '部門セレクトボックス用データ


'■帳票
Dim bHeaderAdded        'SendHTMLHeader内で使用するグローバル変数・
Dim bRunSuccess         '結果成否
Dim apstrPdfName        'PDFファイル名

Dim apstrSql            'データ抽出SQL

'■在庫単価計算ワーク
Dim apstrExeKickDateTime    'バッチ実行日時
Dim apintResultCode         '結果コード

    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "START")

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If

    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Call asGetParameters_MeisaiSearch()
    
    Set apRequestDataMap = New RequestDataMap
    apstrExeKickDateTime = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())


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
    
    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "END" & vbCrLf)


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

        '操作監視履歴(開始)
        If PG_KANSHI="ON" Then
            Call cfSrchWriteLog_Param(Left(apstrExeKickDateTime, 19))
        End If

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------
        If Not afInsertWork_ZaikoTankaWorkData(xCount) Then
            Exit Sub
        End If
        
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "W_在庫単価計算対象 登録件数 -> " & xCount)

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
'*  備考        : ★ コピー元：asMain_MeisaiSearch の Wk作成ﾌﾗｸﾞがONのWk作成処理
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[W_在庫単価計算対象]
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim xCreateDateTime     '操作監視履歴用日時
Dim xlngLoopKigyoCd     '企業CD
Dim xstrLoopTenpoCd     '店舗CD
Dim xblnSkipFlg         'データ読み飛ばしﾌﾗｸﾞ([M_在庫ｺﾝﾄﾛｰﾙ]が存在しない場合：true)
Dim xstrKessanM
Dim xstrKessanD
Dim xintNendoFlg
Dim xintGetudoFlg
Dim xstrGatsudoZen
Dim xIdx
Dim xTempDate

    afInsertWork_ZaikoTankaWorkData = False

    '事前削除処理
    If Not afDeleteWZaikoTankaCalculateTarget() Then
        Exit Function
    End If


    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afInsertWork_ZaikoTankaWorkData")

    '----------------------------------------------
    ' 処理対象企業、店舗の設定
    '----------------------------------------------
    If Not afSetOutputKigyoTenpo() Then
        Exit Function
    End If

    
    For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
        '読み飛ばしﾌﾗｸﾞの初期化
        xblnSkipFlg = False
            
        '処理対象企業CD、店舗CDのセット
        xlngLoopKigyoCd = aparrKigyoLoopDataTbl(xIdx)
        xstrLoopTenpoCd = aparrTenpoLoopDataTbl(xIdx)
        xstrKessanM = aparrKigyoLoopDataTbl_Flg(xIdx,0)
        xstrKessanD = aparrKigyoLoopDataTbl_Flg(xIdx,1)
        xintNendoFlg = aparrKigyoLoopDataTbl_Flg(xIdx,2)
        xintGetudoFlg = aparrKigyoLoopDataTbl_Flg(xIdx,3)
            
        '----------------------------------------------
        ' 在庫コントロールマスタのデータ取得
        '----------------------------------------------
        If Not(afGetZaikoCtlM(xlngLoopKigyoCd)) Then
            If apintResult = SQL_NG then
                Exit Function
            Else
                '[M_在庫ｺﾝﾄﾛｰﾙ]が存在しない企業の場合は次の企業のデータを取得
                xblnSkipFlg = True
            End If
        End If
            
        If Not xblnSkipFlg Then
            
            ' ★コピー元差分★ 単価計算区分＝月別総平均単価 or 先入先出法 の企業が対象
            If apintTankaCalcKbn = P_CON_TANKA_CALC_MONTH_AVG OR apintTankaCalcKbn = P_CON_TANKA_CALC_FIRST_IO Then

                '企業単位で日付情報取得
                apstrTaishoKikan = ""
                Select Case apintRdoKikan
                Case P_CON_KIKAN_GATSUDO    '月度
                    '月度指定の場合は、月度から対象期間FROM～TO、前回棚卸日、今回棚卸日を求める
                    Call csGetGetudoDate(apstrGatsudo, xstrKessanD, xintGetudoFlg, apstrKikanFr, apstrKikanTo)
                    apstrZenTanaDate = cfFormatDateYMD(DateAdd("d", -1, apstrKikanFr))
                    apstrKonTanaDate = apstrKikanTo
                    apstrTaishoKikan = apstrTaishoKikan & cfRequestToCStr("hidselYearF") & "年" & cfRequestToCStr("hidselMonthF") & "月度 ("
                Case P_CON_KIKAN_DATE_RANGE '日付範囲
                    '日付範囲指定の場合は、前回棚卸日、今回棚卸日からから月度、対象期間FROM～TOを求める
                    Call csGetGetudo(apstrZenTanaDate, xstrKessanD, xintGetudoFlg, xstrGatsudoZen)
                    Call csGetGetudo(apstrKonTanaDate, xstrKessanD, xintGetudoFlg, apstrGatsudo)
                    apstrKikanFr = cfFormatDateYMD(DateAdd("d", 1, apstrZenTanaDate))
                    apstrKikanTo = apstrKonTanaDate
                End Select

                '対象期間
                apstrTaishoKikan = apstrTaishoKikan & Left(apstrKikanFr,4) & "年" & Mid(apstrKikanFr,6,2) & "月" & Right(apstrKikanFr,2) & "日(" & WeekDayName(Weekday(apstrKikanFr), True) & ")"
                apstrTaishoKikan = apstrTaishoKikan & " ～ "
                apstrTaishoKikan = apstrTaishoKikan & Left(apstrKikanTo,4) & "年" & Mid(apstrKikanTo,6,2) & "月" & Right(apstrKikanTo,2) & "日(" & WeekDayName(Weekday(apstrKikanTo), True) & ")"
                '締済判定
                apblnIsShimeZumi = (apstrShimeYM >= apstrGatsudo)
                Select Case apintRdoKikan
                Case P_CON_KIKAN_GATSUDO    '月度
                    apstrTaishoKikan = apstrTaishoKikan & ")"
                    apblnIsShimeZumiZen = apblnIsShimeZumi
                Case P_CON_KIKAN_DATE_RANGE '日付範囲
                    apblnIsShimeZumiZen = (apstrShimeYM >= xstrGatsudoZen)
                End Select
                

                '締め年月の翌月の月度終了日を取得（棚卸日が在庫締め年月の翌月以降の場合に使用）
                Call csGetGetudoDate(Left(cfFormatDateYMD(DateAdd("m", 1, apstrShimeYM & "/01")), 7), xstrKessanD, xintGetudoFlg, xTempDate, apstrZaikoShimeYM_next_end)
                
                
                '検索データをワークにINSERT
                If apintTankaCalcKbn <> P_CON_TANKA_CALC_MASTER And apintTankaCalcKbn_Hanseihin = P_CON_TANKA_CALC_KUBUN_HAN_MASTER Then
                    '通常食材と半製品で単価計算区分が異なるため、別々にワークINSERT
                    '①通常食材
                    If Not afCreateWZaikoTankaCalculateTarget(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "0", rWorkCount) Then
                        Exit Function
                    End If
                    '★コピー元差分★ ②半製品の登録は不要（単価計算区分は マスタ単価 固定のため）
                    'If Not afCreateWZaikoTankaCalculateTarget(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, P_CON_TANKA_CALC_MASTER, "1", rWorkCount) Then
                    '    Exit Function
                    'End If
                Else
                    '通常食材と半製品を一括でワークINSERT
                    If Not afCreateWZaikoTankaCalculateTarget(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "", rWorkCount) Then
                        Exit Function
                    End If
                End If
            End If

        End If
            
    Next

    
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


Function afCreateWZaikoTankaCalculateTarget(ByVal pKigyoCd, ByVal pTenpoCd, ByVal vstrKessanD, ByVal vintGetudoFlg, ByVal vintTankaCalcKbn, ByVal vstrHanseihinKbn, ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afCreateWZaikoTankaCalculateTarget()
'*  機能概要    : ワークテーブル作成
'*  引数        : ByVal pKigyoCd         : 企業コード
'*              : ByVal pTenpoCd         : 店舗コード
'*              : ByVal vstrKessanD      : 決算日
'*              : ByVal vintGetudoFlg    : 月度フラグ
'*              : ByVal vintTankaCalcKbn : 単価計算区分
'*              : ByVal vstrHanseihinKbn : 半製品区分
'*              : ByRef rWorkCount       : [W_在庫単価計算対象] 登録件数(OUT)
'*  戻り値      : True:成功 False:失敗
'*  備考        : ★ コピー元：afMakeWk_Meisai
'*              : ★ ワークへの登録対象がコピー元と差異がないこと！！
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim xZenTanaYM      '前回棚卸日の年月
Dim xKonTanaYM      '今回棚卸日の年月
Dim xZenTanaZenYM   '前回棚卸日の年月の前月
Dim xKonTanaZenYM   '今回棚卸日の年月の前月
Dim xZaikoRirekiFromYM   'G_在庫履歴Fを参照する期間のFromの年月(単価計算区分詳細 > 1(在庫Fの単価の引継期間が2ヶ月以上)の時に使用)
Dim xShimeNextYM    '締年月の翌月([G_在庫F]の年月)
Dim xSql
Dim xParameterList
Dim xDBResult
Dim xRcdCount
Dim xTmpArray
Dim xTemp
Dim xTmpSql
Dim xIdx
Dim xSql_TogetsuTanka_Chk
Dim xSql_YokugetsuTanka_Chk
Dim xFromSql

'共通SQL関数用
Dim xObjArgument

    
    afCreateWZaikoTankaCalculateTarget = false
    
    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget1")
    
    '前回棚卸日・今回棚卸日およびこれらの前月の年月
    Call csGetGetudo(apstrZenTanaDate, vstrKessanD, vintGetudoFlg, xZenTanaYM)
    Call csGetGetudo(apstrKonTanaDate, vstrKessanD, vintGetudoFlg, xKonTanaYM)
    xZenTanaZenYM = Left(cfFormatDateYMD(DateAdd("m", -1, xZenTanaYM & "/01")), 7)
    xKonTanaZenYM = Left(cfFormatDateYMD(DateAdd("m", -1, xKonTanaYM & "/01")), 7)
    '締年月の翌月([G_在庫F].[年月])
    xShimeNextYM = Left(cfFormatDateYMD(DateAdd("m", 1, apstrShimeYM & "/01")), 7)
    
    
    ' ★コピー元差分★ 当月翌月フラグ用のテーブルを作成
    xFromSql = ""
    If xZenTanaYM = xShimeNextYM Or xKonTanaYM = xShimeNextYM Then
        '当月を参照する場合
        xFromSql = xFromSql & " SELECT 0 AS [フラグ] "
    End If
    If xZenTanaYM > xShimeNextYM Or xKonTanaYM > xShimeNextYM Then
        '翌月を参照する場合
        If xFromSql <> "" Then
            xFromSql = xFromSql & " UNION "
        End If
        xFromSql = xFromSql & " SELECT 1 AS [フラグ] "
    End If
    If xFromSql = "" Then
        '前回棚卸日・今回棚卸日どちらも締済を参照する場合、ワーク登録不要
        Set xParameterList = Nothing
        Set xObjArgument = Nothing
        afCreateWZaikoTankaCalculateTarget = True
        Exit Function
    End If
    

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "INSERT INTO W_在庫単価計算対象 "
    xSql = xSql & "(作成日時"
    xSql = xSql & ",AspitID"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",部門CD"
    xSql = xSql & ",企業食材CD"
    xSql = xSql & ",当月翌月フラグ"
    xSql = xSql & ",計算対象区分"
    xSql = xSql & ") "
    ' ★コピー元差分★ W_在庫単価計算対象 に必要な項目のみ
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS 作成日時"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    xSql = xSql & ",? AS AspitID"
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    xSql = xSql & ",BASE_TABLE.企業CD"
    xSql = xSql & ",BASE_TABLE.店舗CD"
    xSql = xSql & ",BASE_TABLE.部門CD"
    xSql = xSql & ",BASE_TABLE.企業食材CD"
    xSql = xSql & ",当月翌月.フラグ AS 当月翌月フラグ"
    If ( vintTankaCalcKbn = P_CON_TANKA_CALC_MONTH_AVG ) Then
        xSql = xSql & ",1 AS 計算対象区分"
    Else
        xSql = xSql & ",2 AS 計算対象区分"
    End If
    
    ' ★コピー元差分★ 当月翌月フラグ用のテーブルを作成
    xSql = xSql & " FROM ("
    xSql = xSql & xFromSql
    xSql = xSql & " ) AS 当月翌月 "
    
    xSql = xSql & " CROSS JOIN ("
    
    '○SELECT句
    ' ★コピー元差分★ W_在庫単価計算対象 に必要な項目のみ
    xSql = xSql & "SELECT"
    xSql = xSql & " TBL_食材情報.企業CD"
    xSql = xSql & ",TBL_食材情報.店舗CD"
    xSql = xSql & ",TBL_食材情報.部門CD"
    xSql = xSql & ",TBL_食材情報.企業食材CD"
    
    '○FROM句
    '【M_企業食材】
    '※単価の引継期間が設定されている場合([M_在庫ｺﾝﾄﾛｰﾙ].[単価計算区分詳細] > 0の場合)
    '　引継期間の間動きが無い食材は[G_在庫F]から削除されるため、
    '　対象期間に応じた在庫情報をメインテーブルとしてデータを取得する
    xSql = xSql & " FROM ("
    xSql = xSql & "     SELECT"
    xSql = xSql & "      MAIN_TABLE.[企業CD]"
    xSql = xSql & "     ,MAIN_TABLE.[企業食材CD]"
    xSql = xSql & "     ,MK.[企業食材名称]"
    xSql = xSql & "     ,MK.[大分類CD]"
    xSql = xSql & "     ,MK.[中分類CD]"
    xSql = xSql & "     ,MAIN_TABLE.[店舗CD]"
    xSql = xSql & "     ,MT.[店舗名称]"
    xSql = xSql & "     ,MAIN_TABLE.[部門CD]"
    xSql = xSql & "     ,ISNULL(MB.[部門名称],'未設定') AS 部門名称"
    xSql = xSql & "     ,MK.[配送部門CD]"
    xSql = xSql & "     ,MK.[半製品区分]"
    xSql = xSql & "     ,MK.[半製品原価]"
    xSql = xSql & "     ,MK.[本部在庫単位]"
    '--MAIN_TABLE--
    xSql = xSql & "     FROM ("
    xSql = xSql & "     SELECT"
    xSql = xSql & "      [企業CD]"
    xSql = xSql & "     ,[店舗CD]"
    xSql = xSql & "     ,[部門CD]"
    xSql = xSql & "     ,[企業食材CD]"
    ' ★コピー元差分★ 当月翌月が登録対象なので G_在庫F 固定
    '[前回棚卸の年月] >= [G_在庫].[年月]→前回分、今回分ともに在庫情報は在庫F
    xSql = xSql & "     FROM [G_在庫F] WITH(NOLOCK)"
    xSql = xSql & "     WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(pKigyoCd, 8, 0)  
    xSql = xSql & "     ) AS MAIN_TABLE"
    '--[M_企業食材]
    xSql = xSql & "     LEFT JOIN [M_企業食材] AS MK WITH(NOLOCK)"
    xSql = xSql & "     ON MK.企業CD = MAIN_TABLE.企業CD"
    xSql = xSql & "     AND MK.企業食材CD = MAIN_TABLE.企業食材CD"
    '--[M_店舗]
    xSql = xSql & "     LEFT JOIN [M_店舗] AS MT WITH(NOLOCK)"
    xSql = xSql & "     ON MT.企業CD = MAIN_TABLE.企業CD"
    xSql = xSql & "     AND MT.店舗CD = MAIN_TABLE.店舗CD"
    '--[部門]
    xSql = xSql & "     LEFT JOIN [M_部門] AS MB WITH(NOLOCK)"
    xSql = xSql & "     ON MB.[企業CD] = MAIN_TABLE.[企業CD]"
    xSql = xSql & "     AND MB.[店舗CD] = MAIN_TABLE.[店舗CD]"
    xSql = xSql & "     AND MB.[部門CD] = MAIN_TABLE.[部門CD]"
    
    xSql = xSql & "     WHERE MK.[企業CD] =?"
    Call xParameterList.AddNumeric(pKigyoCd, 8, 0)
    xSql = xSql & " ) AS TBL_食材情報"
    
    ' ★コピー元差分★ WHERE句に含まれない不要な「LEFT JOIN テーブル」を削除


    '【M_業者企業食材(MG)】
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & " M_店舗.企業CD"
    xSql = xSql & ",M_店舗.店舗CD"
    xSql = xSql & ",M_食材企業単価一覧.企業食材CD"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.開始日"
    xSql = xSql & " WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.開始日"
    xSql = xSql & " ELSE M_食材企業単価一覧.開始日"
    xSql = xSql & " END AS 開始日"
    xSql = xSql & ",CASE"
    xSql = xSql & " WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.終了日"
    xSql = xSql & " WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.終了日"
    xSql = xSql & " ELSE M_食材企業単価一覧.終了日"
    xSql = xSql & " END AS 終了日"
    xSql = xSql & ",CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID"
    xSql = xSql & " WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID"
    xSql = xSql & " ELSE M_食材企業単価一覧.食材ID"
    xSql = xSql & " END AS 食材ID"
    xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN M_食材企業単価一覧 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = M_食材企業単価一覧.企業CD"
    xSql = xSql & " LEFT JOIN M_食材地区単価一覧 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = M_食材地区単価一覧.企業CD"
    xSql = xSql & " AND M_店舗.地区CD = M_食材地区単価一覧.地区CD"
    xSql = xSql & " AND M_食材企業単価一覧.企業食材CD = M_食材地区単価一覧.企業食材CD"
    xSql = xSql & " LEFT JOIN M_食材店舗単価一覧 WITH(NOLOCK)"
    xSql = xSql & " ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD"
    xSql = xSql & " AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD"
    xSql = xSql & " AND M_食材企業単価一覧.企業食材CD = M_食材店舗単価一覧.企業食材CD"
    xSql = xSql & ") AS WK_食材単価"
    xSql = xSql & " ON WK_食材単価.企業CD = TBL_食材情報.[企業CD]"
    xSql = xSql & " AND WK_食材単価.店舗CD = TBL_食材情報.[店舗CD]"
    xSql = xSql & " AND WK_食材単価.企業食材CD = TBL_食材情報.[企業食材CD]"
    xSql = xSql & " AND WK_食材単価.[開始日] <= ?"
    xSql = xSql & " AND WK_食材単価.[終了日] > ?"
    Call xParameterList.AddVarchar(apstrKonTanaDate, 10)    '今回棚卸日
    Call xParameterList.AddVarchar(apstrKonTanaDate, 10)    '今回棚卸日
    xSql = xSql & " LEFT JOIN M_業者企業食材 AS MG WITH (NOLOCK)"
    xSql = xSql & " ON MG.食材ID = WK_食材単価.食材ID"

    '【M_単位(TMP_単価単位)】
    xSql = xSql & " LEFT JOIN M_単位 AS TMP_単価単位 WITH (NOLOCK) "
    xSql = xSql & " ON MG.単価単位 = TMP_単価単位.単位CD "
    

    '○WHERE句
    xSql = xSql & " WHERE TBL_食材情報.企業CD = ?"
    Call xParameterList.AddNumeric(pKigyoCd, 8, 0)
    
    xTmpArray = Split(pTenpoCd, ",")
    For xIdx = 0 To UBound(xTmpArray)
        If (xIdx = 0) Then
            xTmpSql = "?"
        Else
            xTmpSql = xTmpSql & ",?"
        End If
        Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
    Next
    xSql = xSql & " AND TBL_食材情報.店舗CD in (" & xTmpSql & ")"
    
    '仕入先
    IF (aplngSelShiire <> 0) Then
        xSql = xSql & " AND MG.業者CD = ? "
        Call xParameterList.AddNumeric(aplngSelShiire, 8, 0)
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget49")
    End If
    
    '食材大分類CD
    IF (aplngSelDaibunrui <> 0) Then
        xSql = xSql & " AND TBL_食材情報.大分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelDaibunrui, 4, 0)
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget50")
    End If
    
    '食材中分類CD
    IF (aplngSelChubunrui <> 0) Then
        xSql = xSql & " AND TBL_食材情報.中分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelChubunrui, 4, 0)
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget51")
    End If
    
    '食材コード
    Select Case apintRdoShokuzai
    Case 0
        '[値指定]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD = ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
           Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget52")
        End If
    Case 1 
        '[複数指定]
        IF (aplngShokuzaiCdF <> "") Then
            xTmpArray = Split(aplngShokuzaiCdF, ",")
            For xIdx = 0 To UBound(xTmpArray)
                If (xIdx = 0) Then
                    xTmpSql = "?"
                Else
                    xTmpSql = xTmpSql & ",?"
                End If
                Call xParameterList.AddVarchar(xTmpArray(xIdx), 13)
            Next
            xSql = xSql & " AND TBL_食材情報.企業食材CD in (" & xTmpSql & ")"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget53")
        End If
    Case 2
        '[前方一致]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD LIKE ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF & "%", 14)
           Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget54")
        End If
    Case 3
        '[範囲指定]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD >= ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
           Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget55")
        End If
        IF (aplngShokuzaiCdT <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD <= ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdT, 13)
           Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget56")
        End If
    End Select
    
    '食材名称
    IF (aplngShokuzaiNm <> "") Then
        xSql = xSql & " AND TBL_食材情報.企業食材名称 LIKE ? "
        Call xParameterList.AddVarchar("%" & aplngShokuzaiNm & "%", 52)
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget57")
    End If
    
    '半製品区分
    If vstrHanseihinKbn <> "" Then
        xSql = xSql & " AND TBL_食材情報.半製品区分 = " & vstrHanseihinKbn
    End If
    
    xSql = xSql & ") AS BASE_TABLE"
    
    '○GROUP BY句
    ' ★コピー元差分★ W_在庫単価計算対象 に必要な項目のみ
    xSql = xSql & " GROUP BY"
    xSql = xSql & " BASE_TABLE.企業CD"
    xSql = xSql & ",BASE_TABLE.店舗CD"
    xSql = xSql & ",BASE_TABLE.部門CD"
    xSql = xSql & ",BASE_TABLE.企業食材CD"
    xSql = xSql & ",当月翌月.フラグ"
    
    '○HAVING句
    ' ★コピー元差分★ HAVING句不要
    
    
    Call csSQLMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget", xSql, xParameterList)
    
    xParameterList.CommandTimeout = 120 'タイムアウト時間延長
    
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWZaikoTankaCalculateTarget(ajax_kick_zaikoTankaBatch.asp)")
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
        Set xObjArgument = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    Set xObjArgument = Nothing
    

    afCreateWZaikoTankaCalculateTarget = True
    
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
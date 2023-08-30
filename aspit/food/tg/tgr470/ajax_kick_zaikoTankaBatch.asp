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
Dim apstrExeKickDateTime    'バッチ実行日時
Dim apintResultCode         '結果コード

'★ meisai_ajax_search.asp で宣言されているのでコピー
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
    Set apRequestDataMap = New RequestDataMap
    apstrExeKickDateTime = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())
    
    ' TODO : 関数にする必要は無い
    Call asGetParameters_MeisaiSearch()
    
    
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


' TODO : meisai_ajax_search.asp のまんまコピー（RequestDataMap.GetStr... に書き直し
Sub asGetParameters_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asGetParameters_MeisaiSearch()
'*  機能概要    : パラメータ取得処理処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim objBASP
    
    Call csMonitorLog("meisai_ajax_search.asp", "asGetParameters_MeisaiSearch")
    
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

    If apblnConst_DebugMode Then
        Dim xTemp
        xTemp = ""
        xTemp = xTemp & "apintDispMode=" & apintDispMode
        xTemp = xTemp & ",apintWkCreate=" & apintWkCreate
        xTemp = xTemp & ",apintAddJyoken=" & apintAddJyoken
        xTemp = xTemp & ",apintBumonMode=" & apintBumonMode
        Call csOutputLogDebug("afInsertWork_ZaikoTankaWorkData(ajax_kick_zaikoTankaBatch.asp)", xTemp, apblnConst_DebugMode)
    End If
    xCreateDateTime = cfFormatDateTime(Now)

    ' TODO : 処理店舗とM_在庫ｺﾝﾄﾛｰﾙ(INNER)を同時に取得したい
    ' TODO : コピー元が企業CD, 店舗CD（配列）で取得している・・・

    ' TODO : 処理見直し
    '----------------------------------------------
    ' 処理対象企業、店舗の設定
    '----------------------------------------------
    If Not afSetOutputKigyoTenpo() Then
        Exit Function
    End If
        
    ' TODO : 処理見直し（不要？
    '----------------------------------------------
    ' M_ｺﾝﾄﾛｰﾙから税率の取得
    '----------------------------------------------
'    If Not(afGetControlM()) Then
'       Exit Function
'    End If
        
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
            
        ' TODO : 処理見直し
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
                
            ' TODO : 処理見直し（不要
            '----------------------------------------------
            ' ワークテーブルのデータ作成
            '----------------------------------------------
            '仕入実績データを事前にワークに登録(▼レスポンス対応)
'            If Not afMakeWk_ShiireData(xlngLoopKigyoCd, xstrLoopTenpoCd) Then
'                Exit Function
'            End If
                
            '検索データをワークにINSERT
            If apintTankaCalcKbn <> P_CON_TANKA_CALC_MASTER And apintTankaCalcKbn_Hanseihin = P_CON_TANKA_CALC_KUBUN_HAN_MASTER Then
                '通常食材と半製品で単価計算区分が異なるため、別々にワークINSERT
                '①通常食材
'                If Not afCreateWZaikoTankaCalculateTarget(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "0") Then
'                    Exit Function
'                End If
                '②半製品
'                If Not afCreateWZaikoTankaCalculateTarget(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, P_CON_TANKA_CALC_MASTER, "1") Then
'                    Exit Function
'                End If
            Else
                '通常食材と半製品を一括でワークINSERT
'                If Not afCreateWZaikoTankaCalculateTarget(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "") Then
'                    Exit Function
'                End If
            End If
                
            ' TODO : 処理見直し（不要
            '検索データをワークのUPDATE
'            If Not afUpdateWk_Meisai() Then
'                Exit Function
'            End If
            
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


' TODO : meisai_ajax_search.asp のまんまコピー（共通化したい
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名      : Function afSetOutputKigyoTenpo()
'*  機能概要    : 出力対象企業/店舗の設定
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xSelectListCnt
    Dim xSelectListTbl()
    Dim xIndex
    Dim xIdx
    
    afSetOutputKigyoTenpo = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afSetOutputKigyoTenpo")
    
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
    
    
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, xSelectListTbl, "afSetOutputKigyoTenpo(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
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


' TODO : meisai_ajax_search.asp のまんまコピー（共通化したい
Function afGetZaikoCtlM(pKigyoCd)
'************************************************************************
'*  関数名      : Function afGetZaikoCtlM
'*  機能概要    : 在庫コントロールマスタからデータを取得する
'*  引数        : pKigyoCd:企業コード
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
Dim xSql
Dim xSelectListCnt
Dim xSelectList()

Dim xParameterList

    afGetZaikoCtlM = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetZaikoCtlM")
    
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
    
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xSelectListCnt, xSelectList, "afGetZaikoCtlM(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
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


Function afCreateWZaikoTankaCalculateTarget(ByVal pKigyoCd, ByVal pTenpoCd, ByVal vstrKessanD, ByVal vintGetudoFlg, ByVal vintTankaCalcKbn, ByVal vstrHanseihinKbn)
'************************************************************************
'*  関数名      : Function afCreateWZaikoTankaCalculateTarget()
'*  機能概要    : ワークテーブル作成
'*  引数        : ByVal pKigyoCd         : 企業コード
'*              : ByVal pTenpoCd         : 店舗コード
'*              : ByVal vstrKessanD      : 決算日
'*              : ByVal vintGetudoFlg    : 月度フラグ
'*              : ByVal vintTankaCalcKbn : 単価計算区分
'*              : ByVal vstrHanseihinKbn : 半製品区分
'*  戻り値      : True:成功 False:失敗
'*  備考        : ★ コピー元：afMakeWk_Meisai
'*              : ★ ワークへの登録対象がコピー元と差異がないこと！！
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

' TODO : 一旦コピーのまま

Dim xZenTanaYM      '前回棚卸日の年月
Dim xKonTanaYM      '今回棚卸日の年月
Dim xZenTanaZenYM   '前回棚卸日の年月の前月
Dim xKonTanaZenYM   '今回棚卸日の年月の前月
Dim xZaikoRirekiFromYM   'G_在庫履歴Fを参照する期間のFromの年月(単価計算区分詳細 > 1(在庫Fの単価の引継期間が2ヶ月以上)の時に使用)
Dim xShimeNextYM    '締年月の翌月([G_在庫F]の年月)
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xTmpArray
Dim xTemp
Dim xTmpSql
Dim xIdx
Dim xSql_TogetsuTanka_Chk
Dim xSql_YokugetsuTanka_Chk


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
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "INSERT INTO SVG_棚卸分析比較表 "
    xSql = xSql & "(作成日時"
    xSql = xSql & ",AspitID"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",対象期間"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",部門CD"
    xSql = xSql & ",前回棚卸日"
    xSql = xSql & ",今回棚卸日"
    xSql = xSql & ",大分類CD"
    xSql = xSql & ",中分類CD"
    xSql = xSql & ",企業食材CD"
    xSql = xSql & ",部門名称"
    xSql = xSql & ",大分類名称"
    xSql = xSql & ",中分類名称"
    xSql = xSql & ",企業食材名称"
    xSql = xSql & ",前回単価"
    xSql = xSql & ",前回棚卸金額"
    xSql = xSql & ",今回単価"
    xSql = xSql & ",今回棚卸金額"
    xSql = xSql & ",単位名称"
    xSql = xSql & ",前回棚卸数"
    xSql = xSql & ",対象期間入荷"
    xSql = xSql & ",対象期間入荷金額"
    xSql = xSql & ",今回棚卸数"
    xSql = xSql & ",実際使用量"
    xSql = xSql & ",実際使用金額"
    xSql = xSql & ",回転数"
    xSql = xSql & ",実績"
    xSql = xSql & ",中分類計フラグ"
    xSql = xSql & ",大分類計フラグ"
    xSql = xSql & ",合計フラグ"
    xSql = xSql & ",在庫締表示"
    xSql = xSql & ",前回棚卸未入力"
    xSql = xSql & ",今回棚卸未入力"
    xSql = xSql & ",消費税区分"
    xSql = xSql & ",新消費税区分"
    xSql = xSql & ",新消費税区分開始日"
    xSql = xSql & ",消費税率区分"
    xSql = xSql & ",消費税端数処理区分"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS 作成日時"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    xSql = xSql & ",? AS AspitID"
     Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    xSql = xSql & ",BASE_TABLE.企業CD"
    
    xSql = xSql & ",? AS 対象期間"
    Call xParameterList.AddVarchar(apstrTaishoKikan, 55)
    xSql = xSql & ",BASE_TABLE.店舗CD"
    If apblnOutputBumon Then
        xSql = xSql & ",BASE_TABLE.部門CD"
    Else
        xSql = xSql & ",0 AS 部門CD"
    End If
    xSql = xSql & ",? AS 前回棚卸日"
    Call xParameterList.AddVarchar(apstrZenTanaDate, 10)
    xSql = xSql & ",? AS 今回棚卸日"
    Call xParameterList.AddVarchar(apstrKonTanaDate, 10)
    xSql = xSql & ",BASE_TABLE.大分類CD"
    xSql = xSql & ",BASE_TABLE.中分類CD"
    xSql = xSql & ",BASE_TABLE.企業食材CD"
    If apblnOutputBumon Then
        xSql = xSql & ",BASE_TABLE.部門名称"
    Else
        xSql = xSql & ",'' AS 部門名称"
    End If
    xSql = xSql & ",BASE_TABLE.大分類名称"
    xSql = xSql & ",BASE_TABLE.中分類名称"
    xSql = xSql & ",BASE_TABLE.企業食材名称"
    xSql = xSql & ",MAX(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & ") AS 前回単価"
    xSql = xSql & ",SUM(ROUND(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & " * BASE_TABLE.前回棚卸数, 0)) AS 前回棚卸金額"
    xSql = xSql & ",MAX(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & ") AS 今回単価"
    xSql = xSql & ",SUM(ROUND(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & " * BASE_TABLE.今回棚卸数, 0)) AS 今回棚卸金額"
    xSql = xSql & ",BASE_TABLE.単位名称"
    xSql = xSql & ",SUM(BASE_TABLE.前回棚卸数) AS 前回棚卸数"
    xSql = xSql & ",SUM(BASE_TABLE.対象期間入荷) AS 対象期間入荷"
    xSql = xSql & ",SUM(BASE_TABLE.対象期間入荷金額) AS 対象期間入荷金額"
    xSql = xSql & ",SUM(BASE_TABLE.今回棚卸数) AS 今回棚卸数"
    xSql = xSql & ",SUM(ROUND(BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数,3)) AS 実際使用量"
    xSql = xSql & ",SUM(ROUND(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & " * BASE_TABLE.前回棚卸数, 0)"
    xSql = xSql & "   + BASE_TABLE.対象期間入荷金額"
    xSql = xSql & "   - ROUND(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & " * BASE_TABLE.今回棚卸数, 0)"
    xSql = xSql & ") AS 実際使用金額"
    xSql = xSql & ",SUM(CASE WHEN ISNULL(BASE_TABLE.今回棚卸数, 0) = 0 THEN 0"
    xSql = xSql & "      ELSE ROUND(ROUND((BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数),2) / BASE_TABLE.今回棚卸数,1)"
    xSql = xSql & "      END) AS 回転数"
    If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
        '※複数部門のデータを集計する場合、1件でも未入力のデータがあれば「理」が表示される
        xSql = xSql & ",CASE WHEN SUM(BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数) < 0"
        xSql = xSql & "      THEN CASE WHEN (MAX(BASE_TABLE.前回棚卸未入力) = 1 OR MAX(BASE_TABLE.今回棚卸未入力) = 1) THEN '？理' ELSE '？' END"
        xSql = xSql & "      WHEN (MAX(BASE_TABLE.前回棚卸未入力) = 1 OR MAX(BASE_TABLE.今回棚卸未入力) = 1) THEN '理'"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget3")
    Else
        '※複数部門のデータを集計する場合、全ての部門で未入力の場合に「未」が表示される
        xSql = xSql & ",CASE WHEN SUM(BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数) < 0 THEN '？'"
        xSql = xSql & "      WHEN MIN(BASE_TABLE.今回棚卸未入力) = 1 THEN '未'"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget4")
    End If
    xSql = xSql & "      ELSE ''"
    xSql = xSql & "      END AS 実績"
    xSql = xSql & ",0 AS 中分類計フラグ"
    xSql = xSql & ",0 AS 大分類計フラグ"
    xSql = xSql & ",0 AS 合計フラグ"
    xSql = xSql & ",? 在庫締表示"
    Call xParameterList.AddVarchar(cfIIf(apblnIsShimeZumi, "在庫締済", "在庫締前"), 8)
    xSql = xSql & ",MIN(BASE_TABLE.前回棚卸未入力) AS 前回棚卸未入力"
    xSql = xSql & ",MIN(BASE_TABLE.今回棚卸未入力) AS 今回棚卸未入力"
    xSql = xSql & ",BASE_TABLE.消費税区分"
    xSql = xSql & ",BASE_TABLE.新消費税区分"
    xSql = xSql & ",BASE_TABLE.新消費税区分開始日"
    xSql = xSql & ",BASE_TABLE.消費税率区分"
    xSql = xSql & ",BASE_TABLE.消費税端数処理区分"
    
    xSql = xSql & " FROM ("
    
    '○SELECT句
    '**********************************************************************
    '*●単価を計算する際に店舗で集計した値(AVG(〇〇単価)等)を使うと正しい値が計算できないので
    '*  部門計を出力する/しないに関わらず部門単位の食材の情報を取得し、
    '*  金額、数量等はあとで集計する
    '**********************************************************************
    xSql = xSql & "SELECT"
    xSql = xSql & " TBL_食材情報.企業CD"
    xSql = xSql & ",TBL_食材情報.店舗CD"
    xSql = xSql & ",TBL_食材情報.部門CD"
    xSql = xSql & ",TBL_食材情報.部門名称"
    
    If apblnOutputDaiBunrui Then    '大分類計を出力
        xSql = xSql & ",TBL_食材情報.大分類CD"
        xSql = xSql & ",MD.大分類名称 AS 大分類名称"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget8")
    Else
        xSql = xSql & ",0 AS 大分類CD"
        xSql = xSql & ", '' AS 大分類名称"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget9")
    End If
    If apblnOutputChuBunrui Then    '中分類計を出力
        xSql = xSql & ",TBL_食材情報.中分類CD"
        xSql = xSql & ",MC.中分類名称 AS 中分類名称"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget10")
    Else
        xSql = xSql & ",0 AS 中分類CD"
        xSql = xSql & ",'' AS 中分類名称"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget11")
    End If
    xSql = xSql & ",TBL_食材情報.企業食材CD"
    xSql = xSql & ",CONVERT(VARCHAR(50), TBL_食材情報.企業食材名称 + CASE WHEN MG.規格 IS NULL OR MG.規格 = '' THEN '' ELSE '【' + MG.規格 + '】' END) AS 企業食材名称"
    
    xSql = xSql & ",MG.消費税区分"
    xSql = xSql & ",MG.新消費税区分"
    xSql = xSql & ",MG.新消費税区分開始日"
    xSql = xSql & ",MG.消費税率区分"
    xSql = xSql & ",[M_企業仕入先].消費税端数処理区分"
    
    '判別用
    xSql = xSql & ",CASE WHEN TMP_前回棚卸.棚卸数 IS NULL THEN 1 ELSE 0 END AS 前回棚卸未入力"
    xSql = xSql & ",CASE WHEN TMP_今回棚卸.棚卸数 IS NULL THEN 1 ELSE 0 END AS 今回棚卸未入力"
    
    '前回単価・今回単価（詳細設計書の補足資料参照）
    
    '***締済時の単価取得方法**********************************************
    '*①：[G_棚卸F].[棚卸単価]
    '*②：①が存在しない場合→[G_在庫履歴F].[当月末棚卸単価]
    '*③：②=0の場合→[G_在庫履歴F].[当月末棚卸金額]/[G_在庫履歴F].[当月末棚卸数](小数第三位で四捨五入)
    '*④：③で当月末棚卸数=0の場合→単価計算区分に従って[G_在庫履歴F].[当月末最終仕入単価 or 当月末月別総平均単価]
    '*　　（マスタ単価の場合は0）
    '*********************************************************************
    
    '<前回単価>
    Select Case vintTankaCalcKbn
    Case P_CON_TANKA_CALC_LAST_SHIIRE   '◆単価計算区分＝最終仕入単価◆
        xSql = xSql & ",ROUND(CASE"
        '【締済み】
        xSql = xSql & " WHEN ? < ?"
        Call xParameterList.AddVarchar(xZenTanaYM, 7)   '前回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "      CASE WHEN TMP_前回棚卸.棚卸単価 IS NOT NULL THEN TMP_前回棚卸.棚卸単価"
        xSql = xSql & "           WHEN IsNUll(在庫履歴_前回.当月末棚卸単価,0) <> 0  THEN 在庫履歴_前回.当月末棚卸単価"
        xSql = xSql & "           ELSE "
        xSql = xSql & "             CASE WHEN IsNUll(在庫履歴_前回.当月末棚卸数,0) <> 0 "
        xSql = xSql & "                  THEN ROUND(在庫履歴_前回.当月末棚卸金額/在庫履歴_前回.当月末棚卸数,2)"
        xSql = xSql & "                  ELSE IsNull(在庫履歴_前回.当月末最終仕入単価,0)"
        xSql = xSql & "             END"
        xSql = xSql & "      END"
        '【当月】
        xSql = xSql & " WHEN ? = ?"
        Call xParameterList.AddVarchar(xZenTanaYM, 7)   '前回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN ISNULL(GZ.当月末最終仕入単価, 0)"
        '【翌月以降】 
        xSql = xSql & " ELSE ISNULL(GZ.翌月末最終仕入単価, 0)"
        xSql = xSql & " END"
        If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
            xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
        End If
        xSql = xSql & ",2) AS 前回単価"
    
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget12")
        
    Case P_CON_TANKA_CALC_MONTH_AVG     '◆単価計算区分＝月別総平均単価◆
        xSql = xSql & ",ROUND(CASE"
        '【締済み】
        xSql = xSql & " WHEN ? < ?"
        Call xParameterList.AddVarchar(xZenTanaYM, 7)   '前回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "      CASE WHEN TMP_前回棚卸.棚卸単価 IS NOT NULL THEN TMP_前回棚卸.棚卸単価"
        xSql = xSql & "           WHEN IsNUll(在庫履歴_前回.当月末棚卸単価,0) <> 0  THEN 在庫履歴_前回.当月末棚卸単価"
        xSql = xSql & "           ELSE "
        xSql = xSql & "             CASE WHEN IsNUll(在庫履歴_前回.当月末棚卸数,0) <> 0 "
        xSql = xSql & "                  THEN ROUND(在庫履歴_前回.当月末棚卸金額/在庫履歴_前回.当月末棚卸数,2)"
        xSql = xSql & "                  ELSE IsNull(在庫履歴_前回.当月末月別総平均単価,0)"
        xSql = xSql & "             END"
        xSql = xSql & "      END"
        '【当月】
        xSql = xSql & " WHEN ? = ?"
        Call xParameterList.AddVarchar(xZenTanaYM, 7)   '前回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "(CASE WHEN GZ.当月入庫数 > 0 or ISNULL(GZ.前月末月別総平均単価,0) = 0"
        xSql = xSql & " THEN ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0)"
        xSql = xSql & " ELSE ISNULL(GZ.前月末月別総平均単価,0)"
        xSql = xSql & " END)"
        xSql = xSql & " ELSE "
        '※翌月以降パターンここから
        xSql = xSql & "(CASE"
        xSql = xSql & " WHEN GZ.翌月入庫数 > 0 AND GZ.当月入庫数 > 0"
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0) * GZ.当月末理論在庫数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末理論在庫数 + GZ.翌月入庫数), 0), 0)"
        Else
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0) * GZ.当月末棚卸数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末棚卸数 + GZ.翌月入庫数), 0), 0)"
        End If
        xSql = xSql & " WHEN GZ.翌月入庫数 > 0 AND GZ.当月入庫数 <= 0"  '※ちょっと考えにくいパターン
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL(GZ.前月末月別総平均単価,0) * GZ.当月末理論在庫数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末理論在庫数 + GZ.翌月入庫数), 0), 0)"
        Else
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL(GZ.前月末月別総平均単価,0) * GZ.当月末棚卸数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末棚卸数 + GZ.翌月入庫数), 0), 0)"
        End If
        xSql = xSql & " WHEN GZ.翌月入庫数 <= 0 AND GZ.当月入庫数 > 0"
        xSql = xSql & " THEN ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0)"
        xSql = xSql & " ELSE ISNULL(GZ.前月末月別総平均単価,0)"
        xSql = xSql & " END)"
        '※翌月以降パターンここまで
        xSql = xSql & " END"
        If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
            xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
        End If
        xSql = xSql & ",2) AS 前回単価"
        
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget13")
    Case P_CON_TANKA_CALC_MASTER    '◆単価計算区分＝マスタ単価◆
        
        xSql = xSql & ",ROUND(CASE"
        '【締済み】
        xSql = xSql & " WHEN ? < ?"
        Call xParameterList.AddVarchar(xZenTanaYM, 7)   '前回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "      CASE WHEN TMP_前回棚卸.棚卸単価 IS NOT NULL THEN TMP_前回棚卸.棚卸単価"
        xSql = xSql & "           WHEN IsNUll(在庫履歴_前回.当月末棚卸単価,0) <> 0 THEN 在庫履歴_前回.当月末棚卸単価"
        xSql = xSql & "           ELSE "
        xSql = xSql & "             CASE WHEN IsNUll(在庫履歴_前回.当月末棚卸数,0) <> 0 "
        xSql = xSql & "                  THEN ROUND(在庫履歴_前回.当月末棚卸金額/在庫履歴_前回.当月末棚卸数,2)"
        xSql = xSql & "                  ELSE 0"
        xSql = xSql & "             END"
        xSql = xSql & "      END"
        '【締前】
        xSql = xSql & " ELSE ISNULL("
        xSql = xSql & "     CASE WHEN TBL_食材情報.半製品区分 = 1"
        '◆半製品の場合◆
        xSql = xSql & "           THEN"
        xSql = xSql & afCreateSQL_HanseihinMasterTanka("TEMP_前回棚卸日マスタ単価", apstrZenTanaDate, xParameterList)
        '◆食材の場合◆
        xSql = xSql & "           ELSE"
        xSql = xSql & afCreateSQL_ShokuzaiMasterTanka("TEMP_前回棚卸日マスタ単価", apstrZenTanaDate, xParameterList)
        xSql = xSql & "           END"
        xSql = xSql & " ,0)"
        xSql = xSql & " END"
        
        If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
            xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
        End If
        xSql = xSql & ",2) AS 前回単価"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget14")
    End Select
    
    
    '<今回単価>
    Select Case vintTankaCalcKbn
    Case P_CON_TANKA_CALC_LAST_SHIIRE    '◆単価計算区分＝最終仕入単価◆
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget15")
        
        xSql = xSql & ",ROUND(CASE"
        '【締済み】
        xSql = xSql & " WHEN ? < ?"
        Call xParameterList.AddVarchar(xKonTanaYM, 7)   '今回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "      CASE WHEN TMP_今回棚卸.棚卸単価 IS NOT NULL THEN TMP_今回棚卸.棚卸単価"
        xSql = xSql & "           WHEN IsNUll(在庫履歴_今回.当月末棚卸単価,0) <> 0  THEN 在庫履歴_今回.当月末棚卸単価"
        xSql = xSql & "           ELSE "
        xSql = xSql & "             CASE WHEN IsNUll(在庫履歴_今回.当月末棚卸数,0) <> 0 "
        xSql = xSql & "                  THEN ROUND(在庫履歴_今回.当月末棚卸金額/在庫履歴_今回.当月末棚卸数,2)"
        xSql = xSql & "                  ELSE IsNull(在庫履歴_今回.当月末最終仕入単価,0)"
        xSql = xSql & "             END"
        xSql = xSql & "      END"
        '【当月】
        xSql = xSql & " WHEN ? = ?"
        Call xParameterList.AddVarchar(xKonTanaYM, 7)   '今回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN ISNULL(GZ.当月末最終仕入単価, 0)"
        '【翌月以降】 
        xSql = xSql & " ELSE ISNULL(GZ.翌月末最終仕入単価, 0)"
        xSql = xSql & " END"
        If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
            xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget16")
        End If
        xSql = xSql & ",2) AS 今回単価"
        

    Case P_CON_TANKA_CALC_MONTH_AVG '◆単価計算区分＝月別総平均単価◆
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget17")
        
        xSql = xSql & ",ROUND(CASE"
        '【締済み】
        xSql = xSql & " WHEN ? < ?"
        Call xParameterList.AddVarchar(xKonTanaYM, 7)   '今回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "      CASE WHEN TMP_今回棚卸.棚卸単価 IS NOT NULL THEN TMP_今回棚卸.棚卸単価"
        xSql = xSql & "           WHEN IsNUll(在庫履歴_今回.当月末棚卸単価,0) <> 0  THEN 在庫履歴_今回.当月末棚卸単価"
        xSql = xSql & "           ELSE "
        xSql = xSql & "             CASE WHEN IsNUll(在庫履歴_今回.当月末棚卸数,0) <> 0 "
        xSql = xSql & "                  THEN ROUND(在庫履歴_今回.当月末棚卸金額/在庫履歴_今回.当月末棚卸数,2)"
        xSql = xSql & "                  ELSE IsNull(在庫履歴_今回.当月末月別総平均単価,0)"
        xSql = xSql & "             END"
        xSql = xSql & "      END"
        '【当月】
        xSql = xSql & " WHEN ? = ?"
        Call xParameterList.AddVarchar(xKonTanaYM, 7)   '今回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "(CASE WHEN GZ.当月入庫数 > 0 or ISNULL(GZ.前月末月別総平均単価,0) = 0"
        xSql = xSql & " THEN ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0)"
        xSql = xSql & " ELSE ISNULL(GZ.前月末月別総平均単価,0)"
        xSql = xSql & " END)"
        xSql = xSql & " ELSE "
        '※翌月以降パターンここから
        xSql = xSql & "(CASE"
        xSql = xSql & " WHEN GZ.翌月入庫数 > 0 AND GZ.当月入庫数 > 0"
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0) * GZ.当月末理論在庫数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末理論在庫数 + GZ.翌月入庫数), 0), 0)"
        Else
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0) * GZ.当月末棚卸数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末棚卸数 + GZ.翌月入庫数), 0), 0)"
        End If
        xSql = xSql & " WHEN GZ.翌月入庫数 > 0 AND GZ.当月入庫数 <= 0"    '※ちょっと考えにくいパターン
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL(GZ.前月末月別総平均単価,0) * GZ.当月末理論在庫数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末理論在庫数 + GZ.翌月入庫数), 0), 0)"
        Else
            xSql = xSql & " THEN ISNULL((ROUND(ISNULL(GZ.前月末月別総平均単価,0) * GZ.当月末棚卸数, 0) + GZ.翌月入庫金額) / NULLIF((GZ.当月末棚卸数 + GZ.翌月入庫数), 0), 0)"
        End If
        xSql = xSql & " WHEN (GZ.翌月入庫数 <= 0 AND GZ.当月入庫数 > 0) OR ISNULL(GZ.前月末月別総平均単価,0)=0"
        xSql = xSql & " THEN ISNULL((GZ.前月末棚卸金額 + GZ.当月入庫金額) / NULLIF((GZ.前月末棚卸数 + GZ.当月入庫数), 0), 0)"
        xSql = xSql & " ELSE ISNULL(GZ.前月末月別総平均単価,0)"
        xSql = xSql & " END)"
        '※翌月以降パターンここまで
        xSql = xSql & " END"
        If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
            xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget18")
        End If
        xSql = xSql & ",2) AS 今回単価"
        
    Case P_CON_TANKA_CALC_MASTER    '◆単価計算区分＝マスタ単価◆
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget19")
        
        xSql = xSql & ",ROUND(CASE"
        '【締済み】
        xSql = xSql & " WHEN ? < ?"
        Call xParameterList.AddVarchar(xKonTanaYM, 7)   '今回棚卸日の年月
        Call xParameterList.AddVarchar(xShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
        xSql = xSql & " THEN "
        xSql = xSql & "      CASE WHEN TMP_今回棚卸.棚卸単価 IS NOT NULL THEN TMP_今回棚卸.棚卸単価"
        xSql = xSql & "           WHEN IsNUll(在庫履歴_今回.当月末棚卸単価,0) <> 0  THEN 在庫履歴_今回.当月末棚卸単価"
        xSql = xSql & "           ELSE "
        xSql = xSql & "             CASE WHEN IsNUll(在庫履歴_今回.当月末棚卸数,0) <> 0 "
        xSql = xSql & "                  THEN ROUND(在庫履歴_今回.当月末棚卸金額/在庫履歴_今回.当月末棚卸数,2)"
        xSql = xSql & "                  ELSE 0"
        xSql = xSql & "             END"
        xSql = xSql & "      END"
        '【締前】
        xSql = xSql & " ELSE ISNULL("
        xSql = xSql & "     CASE WHEN TBL_食材情報.半製品区分 = 1"
        '◆半製品の場合◆
        xSql = xSql & "           THEN"
        xSql = xSql & afCreateSQL_HanseihinMasterTanka("TEMP_今回棚卸日マスタ単価", apstrKonTanaDate, xParameterList)
        '◆食材の場合◆
        xSql = xSql & "           ELSE"
        xSql = xSql & afCreateSQL_ShokuzaiMasterTanka("TEMP_今回棚卸日マスタ単価", apstrKonTanaDate, xParameterList)
        xSql = xSql & "           END"
        xSql = xSql & " ,0)"
        xSql = xSql & " END"
        If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
            xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget20")
        End If
        xSql = xSql & ",2) AS 今回単価"
        
    End Select
    '●※単価の計算結果が0だった場合用の棚卸Fの単価情報
    xSql = xSql & ",ROUND(ISNULL(TMP_前回棚卸.棚卸単価,0)"
    If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
        xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
    End If
    xSql = xSql & ",2) AS 前回単価_棚卸F"
    xSql = xSql & ",ROUND(ISNULL(TMP_今回棚卸.棚卸単価,0)"
    If (apintTankaTani = 2) Then    '単価単位使用区分＝2:(棚卸単位優先)
        xSql = xSql & " / CASE WHEN ISNULL(MTTH.変換倍率, 0) = 0 THEN 1 ELSE MTTH.変換倍率 END"
    End If
    xSql = xSql & ",2) AS 今回単価_棚卸F"
    
    
    If (apintTankaTani = 1) Then
        '単価単位使用区分＝1:(単価単位使用)
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget22")
        
        '--単位
        xSql = xSql & ",ISNULL(TMP_単価単位.単位名称,TMP_半製品単位.単位名称) AS 単位名称"
        '--前回棚卸数
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & "," & afCreateSQL_TheoreticalValue(0, xShimeNextYM, xZenTanaYM, xParameterList) & " AS 前回棚卸数"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget23")
        Else
            xSql = xSql & ",ROUND(ISNULL(TMP_前回棚卸.棚卸数,0),3) AS 前回棚卸数"
        End If
        '--対象期間入荷
        xSql = xSql & ",ROUND("
        xSql = xSql & "ISNULL(仕入伝票.仕入数量,0)"
        xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
        xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
        If apblnChkHaiki Then
            xSql = xSql & "-ISNULL(GS.廃棄数量,0)"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget24")
        End If
        xSql = xSql & ",3) AS 対象期間入荷"
        '--対象期間入荷金額
        xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額,0)" 
        xSql = xSql & "+ISNULL(TMP_振替入庫.振替金額,0)"
        xSql = xSql & "-ISNULL(TMP_振替出庫.振替金額,0)"
        If apblnChkHaiki Then
            xSql = xSql & "-ISNULL(GS.廃棄金額,0) "
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget25")
        End If
        xSql = xSql & " AS 対象期間入荷金額"
        '--今回棚卸数
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & "," & afCreateSQL_TheoreticalValue(1, xShimeNextYM, xKonTanaYM, xParameterList) & " AS 今回棚卸数"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget26")
        Else
            xSql = xSql & ",ROUND(ISNULL(TMP_今回棚卸.棚卸数,0),3) AS 今回棚卸数"
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget27")
        End If

    Else
        '単価単位使用区分＝2:(棚卸単位優先)
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget28")
        
        '--単位
        xSql = xSql & ",ISNULL(TMP_棚卸単位.単位名称, ISNULL(TMP_単価単位.単位名称, TMP_半製品単位.単位名称)) AS 単位名称"
        '--前回棚卸数
        If aplngHacchuTaniUseKubun = 1 Or aplngCookTaniUseKubun = 1 Then
            '※棚卸単位優先かつ発注単位使用区分または調理単位使用区分にチェックがある場合、
            '※棚卸入力([G_中間棚卸F])で入力された数量は、棚卸単位ではない可能性があるので、
            '※[G_棚卸F]と[M_棚卸単位変換]から計算する必要がある
            '※※入力数量と変換倍率が割り切れない場合、入力数量と変わる可能性あり
            If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
                '<未入力食材を理論値で表示する場合>
                xSql = xSql & ",ROUND("
                xSql = xSql & afCreateSQL_TheoreticalValue(0, xShimeNextYM, xZenTanaYM, xParameterList)
                xSql = xSql & " * ISNULL(MTTH.変換倍率,1)"
                xSql = xSql & " ,3) AS 前回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget29")
            Else
                xSql = xSql & ",ROUND(ISNULL(ISNULL(TMP_前回棚卸.棚卸数 * MTTH.変換倍率, TMP_前回棚卸.棚卸数), 0), 3) AS 前回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget30")
            End If
        Else
            '※[G_棚卸F]から棚卸数を参照する場合（件数 > 1）があるので、真のほうの分岐と同じように計算する必要がある
            If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
                '<未入力食材を理論値で表示する場合>
                xSql = xSql & ",CASE WHEN TMP_前回棚卸.中間棚卸件数 > 1 THEN"
                xSql = xSql & "  ROUND("
                xSql = xSql & afCreateSQL_TheoreticalValue(0, xShimeNextYM, xZenTanaYM, xParameterList)
                xSql = xSql & " * ISNULL(MTTH.変換倍率,1)"
                xSql = xSql & " ,3)"
                xSql = xSql & " ELSE "
                xSql = xSql & afCreateSQL_TheoreticalValue(0, xShimeNextYM, xZenTanaYM, xParameterList)
                xSql = xSql & " END AS 前回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget29")
            Else
                xSql = xSql & ",CASE WHEN TMP_前回棚卸.中間棚卸件数 > 1 THEN"
                xSql = xSql & "  ROUND(ISNULL(ISNULL(TMP_前回棚卸.棚卸数 * MTTH.変換倍率, TMP_前回棚卸.棚卸数), 0), 3) "
                xSql = xSql & " ELSE "
                xSql = xSql & "  ROUND(ISNULL(TMP_前回棚卸.棚卸数,0),3)"
                xSql = xSql & " END AS 前回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget30")
            End If
        End If
        '--対象期間入荷
        xSql = xSql & ",ROUND("
        xSql = xSql & "(ISNULL(仕入伝票.仕入数量,0)"
        xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
        xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
        If apblnChkHaiki Then
            xSql = xSql & "-ISNULL(GS.廃棄数量,0) "
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget31")
        End If
        xSql = xSql & ") * ISNULL(MTTH.変換倍率,1) "
        xSql = xSql & ",3) AS 対象期間入荷"
        '--対象期間入荷金額
        xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額,0)"
        xSql = xSql & "+ISNULL(TMP_振替入庫.振替金額,0)"
        xSql = xSql & "-ISNULL(TMP_振替出庫.振替金額,0)"
        If apblnChkHaiki Then
            xSql = xSql & "-ISNULL(GS.廃棄金額,0) "
            Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget33")
        End If
        xSql = xSql & " AS 対象期間入荷金額"
        '--今回棚卸数
        If aplngHacchuTaniUseKubun = 1 Or aplngCookTaniUseKubun = 1 Then
            '※棚卸単位優先かつ発注単位使用区分または調理単位使用区分にチェックがある場合、
            '※棚卸入力([G_中間棚卸F])で入力された数量は、棚卸単位ではない可能性があるので、
            '※[G_棚卸F]と[M_棚卸単位変換]から計算する必要がある
            '※※入力数量と変換倍率が割り切れない場合、入力数量と変わる可能性あり
            If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
                '<未入力食材を理論値で表示する場合>
                xSql = xSql & ",ROUND("
                xSql = xSql & afCreateSQL_TheoreticalValue(1, xShimeNextYM, xKonTanaYM, xParameterList)
                xSql = xSql & " * ISNULL(MTTH.変換倍率,1)"
                xSql = xSql & " ,3) AS 今回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget34")
            Else
                xSql = xSql & ",ROUND(ISNULL(ISNULL(TMP_今回棚卸.棚卸数 * MTTH.変換倍率, TMP_今回棚卸.棚卸数),0),3) AS 今回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget35")
            End If
        Else
            '※[G_棚卸F]から棚卸数を参照する場合（件数 > 1）があるので、真のほうの分岐と同じように計算する必要がある
            If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
                '<未入力食材を理論値で表示する場合>
                xSql = xSql & ",CASE WHEN TMP_今回棚卸.中間棚卸件数 > 1 THEN"
                xSql = xSql & "  ROUND("
                xSql = xSql & afCreateSQL_TheoreticalValue(1, xShimeNextYM, xKonTanaYM, xParameterList)
                xSql = xSql & " * ISNULL(MTTH.変換倍率,1)"
                xSql = xSql & " ,3)"
                xSql = xSql & " ELSE "
                xSql = xSql & afCreateSQL_TheoreticalValue(1, xShimeNextYM, xKonTanaYM, xParameterList)
                xSql = xSql & " END AS 今回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget34")
            Else
                xSql = xSql & ",CASE WHEN TMP_今回棚卸.中間棚卸件数 > 1 THEN"
                xSql = xSql & "  ROUND(ISNULL(ISNULL(TMP_今回棚卸.棚卸数 * MTTH.変換倍率, TMP_今回棚卸.棚卸数),0),3)"
                xSql = xSql & " ELSE "
                xSql = xSql & "  ROUND(ISNULL(TMP_今回棚卸.棚卸数,0),3)"
                xSql = xSql & " END AS 今回棚卸数"
                Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget35")
            End If
        End If

    End If
    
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
    If xZenTanaYM < xShimeNextYM Then
        '[前回棚卸の年月] < [G_在庫].[年月]→前回分の在庫情報は在庫履歴F
        xSql = xSql & "     FROM [G_在庫履歴F] WITH(NOLOCK)"
        xSql = xSql & "     WHERE [企業CD] = ?"
        xSql = xSql & "     AND [年月] = ?"
        Call xParameterList.AddNumeric(pKigyoCd, 8, 0)  
        Call xParameterList.AddVarchar(xZenTanaYM, 7)    '前回棚卸日の年月
        xSql = xSql & "     UNION"
        xSql = xSql & "     SELECT"
        xSql = xSql & "      [企業CD]"
        xSql = xSql & "     ,[店舗CD]"
        xSql = xSql & "     ,[部門CD]"
        xSql = xSql & "     ,[企業食材CD]"
        If xKonTanaYM < xShimeNextYM Then
            '[今回棚卸の年月] < [G_在庫].[年月]→今回分の在庫情報も在庫履歴F
            xSql = xSql & "     FROM [G_在庫履歴F] WITH(NOLOCK)"
            xSql = xSql & "     WHERE [企業CD] = ?"
            xSql = xSql & "     AND [年月] = ?"
            Call xParameterList.AddNumeric(pKigyoCd, 8, 0)  
            Call xParameterList.AddVarchar(xKonTanaYM, 7)  '今回棚卸日の年月
        Else
            '[今回棚卸の年月] >= [G_在庫].[年月]→今回分の在庫情報は在庫F
            xSql = xSql & "     FROM [G_在庫F] WITH(NOLOCK)"
            xSql = xSql & "     WHERE [企業CD] = ?"
            Call xParameterList.AddNumeric(pKigyoCd, 8, 0)  
        End If

    Else
        '[前回棚卸の年月] >= [G_在庫].[年月]→前回分、今回分ともに在庫情報は在庫F
        xSql = xSql & "     FROM [G_在庫F] WITH(NOLOCK)"
        xSql = xSql & "     WHERE [企業CD] = ?"
        Call xParameterList.AddNumeric(pKigyoCd, 8, 0)  
    End If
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
    
    
    '【G_在庫F(単価取得に使用)】
    If vintTankaCalcKbn = P_CON_TANKA_CALC_MONTH_AVG And apintTankaCalcKbn_2 = P_CON_TANKA_CALC_2_TENPO Then
        '単価計算区分 = 1(月別総平均単価) And 単価計算区分2=1(店舗単位)の場合
        xSql = xSql & " LEFT JOIN [VG_在庫_店舗単位] AS GZ WITH(NOLOCK)"
        xSql = xSql & " ON GZ.企業CD = TBL_食材情報.企業CD"
        xSql = xSql & " AND GZ.企業食材CD = TBL_食材情報.企業食材CD"
        xSql = xSql & " AND GZ.店舗CD = TBL_食材情報.店舗CD"
    Else
        '単価計算区分 <> 1(最終仕入単価 or マスタ単価) or 単価計算区分2=0(部門単位)の場合
        xSql = xSql & " LEFT JOIN [VG_在庫] AS GZ WITH(NOLOCK)"
        xSql = xSql & " ON GZ.企業CD = TBL_食材情報.企業CD"
        xSql = xSql & " AND GZ.企業食材CD = TBL_食材情報.企業食材CD"
        xSql = xSql & " AND GZ.店舗CD = TBL_食材情報.店舗CD"
        xSql = xSql & " AND GZ.部門CD = TBL_食材情報.部門CD"
    End If
    
    '【G_在庫F(理論在庫数の取得に使用)】
    xSql = xSql & " LEFT JOIN [VG_在庫] AS GZ_数量 WITH(NOLOCK)"
    xSql = xSql & " ON GZ_数量.企業CD = TBL_食材情報.企業CD"
    xSql = xSql & " AND GZ_数量.企業食材CD = TBL_食材情報.企業食材CD"
    xSql = xSql & " AND GZ_数量.店舗CD = TBL_食材情報.店舗CD"
    xSql = xSql & " AND GZ_数量.部門CD = TBL_食材情報.部門CD"
    
    
    '【M_大分類】
    xSql = xSql & " LEFT JOIN [M_大分類] AS MD WITH(NOLOCK)"
    xSql = xSql & " ON TBL_食材情報.企業CD   = MD.企業CD"
    xSql = xSql & " AND TBL_食材情報.大分類CD = MD.大分類CD"
    
    '【M_中分類】
    xSql = xSql & " LEFT JOIN [M_中分類] AS MC WITH(NOLOCK)"
    xSql = xSql & " ON TBL_食材情報.企業CD   = MC.企業CD"
    xSql = xSql & " AND TBL_食材情報.大分類CD = MC.大分類CD"
    xSql = xSql & " AND TBL_食材情報.中分類CD = MC.中分類CD"
    
    If (apintKeihiKbn = 0) Then    '経費科目在庫計上区分＝0:(計上しない)
        '【M_科目】
        xSql = xSql & " LEFT JOIN [M_科目] AS MDK WITH(NOLOCK)"
        xSql = xSql & " ON MD.企業CD = MDK.企業CD"
        xSql = xSql & " AND MD.科目CD = MDK.科目CD"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget36")
    End If
    
    
    '【G_棚卸F(TMP_前回棚卸)】
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT"
    xSql = xSql & " [G_棚卸F].企業CD"
    xSql = xSql & ",[G_棚卸F].店舗CD"
    xSql = xSql & ",[G_棚卸F].企業食材CD"
    xSql = xSql & ",[G_棚卸F].部門CD"
    xSql = xSql & ",ISNULL([G_棚卸F].棚卸単価,0)   AS 棚卸単価"
    If (apintTankaTani = 1) OR (apintTankaTani = 2 AND (aplngHacchuTaniUseKubun = 1 Or aplngCookTaniUseKubun = 1)) Then
        '単価単位使用区分＝1:(単価単位使用) または 単価単位使用区分＝2:(棚卸単位優先) かつ 発注単位使用区分=1または調理単位使用区分=1
        xSql = xSql & ",ISNULL([G_棚卸F].棚卸数,0)     AS 棚卸数"
        xSql = xSql & ",ISNULL([G_棚卸F].棚卸金額,0)   AS 棚卸金額"
        xSql = xSql & " FROM [G_棚卸F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_棚卸F].年月日 = ? "     '前回棚卸日
        Call xParameterList.AddVarchar(apstrZenTanaDate, 10)
    Else
        '単価単位使用区分＝2:(棚卸単位優先)
        '棚卸数：[G_中間棚卸F]にレコードが2件以上ある場合は[G_棚卸F]、1件の場合は[G_中間棚卸F]を参照する。
        xSql = xSql & ",ISNULL(CASE WHEN TMP_中間棚卸.件数 > 1 THEN [G_棚卸F].棚卸数 ELSE TMP_中間棚卸.棚卸数 END,0) AS 棚卸数"
        xSql = xSql & ",ISNULL([G_棚卸F].棚卸金額,0) AS 棚卸金額"
        xSql = xSql & ",件数 AS 中間棚卸件数"
        xSql = xSql & " FROM [G_棚卸F] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN ( " 
        xSql = xSql & "     SELECT " 
        xSql = xSql & "     COUNT(*) AS 件数 " 
        xSql = xSql & "    ,MAX(ISNULL([棚卸数],0)) AS 棚卸数 " 
        xSql = xSql & "    ,[企業CD] " 
        xSql = xSql & "    ,[店舗CD] " 
        xSql = xSql & "    ,[部門CD] " 
        xSql = xSql & "    ,[年月日] " 
        xSql = xSql & "    ,[企業食材CD] " 
        xSql = xSql & "     FROM [G_中間棚卸F] WITH(NOLOCK) " 
        xSql = xSql & "     GROUP BY " 
        xSql = xSql & "     [企業CD] " 
        xSql = xSql & "    ,[店舗CD] " 
        xSql = xSql & "    ,[部門CD] " 
        xSql = xSql & "    ,[年月日] " 
        xSql = xSql & "    ,[企業食材CD] " 
        xSql = xSql & "   ) AS TMP_中間棚卸 "
        xSql = xSql & "    ON  TMP_中間棚卸.企業CD     = G_棚卸F.[企業CD] "
        xSql = xSql & "    AND TMP_中間棚卸.店舗CD     = G_棚卸F.[店舗CD] "
        xSql = xSql & "    AND TMP_中間棚卸.部門CD     = G_棚卸F.[部門CD] "
        xSql = xSql & "    AND TMP_中間棚卸.年月日     = G_棚卸F.[年月日] "
        xSql = xSql & "    AND TMP_中間棚卸.企業食材CD = G_棚卸F.[企業食材CD] "
        xSql = xSql & " WHERE [G_棚卸F].年月日 = ? "     '前回棚卸日
        Call xParameterList.AddVarchar(apstrZenTanaDate, 10)
        xSql = xSql & "   AND TMP_中間棚卸.件数 > 0 "    'INNER JOINと同じ動きをしたいため、[G_中間棚卸F]が無いものは除外。
    End If
    xSql = xSql & ") AS TMP_前回棚卸"
    xSql = xSql & "  ON TBL_食材情報.企業CD = TMP_前回棚卸.企業CD"
    xSql = xSql & " AND TBL_食材情報.店舗CD = TMP_前回棚卸.店舗CD"
    xSql = xSql & " AND TBL_食材情報.企業食材CD = TMP_前回棚卸.企業食材CD"
    xSql = xSql & " AND TBL_食材情報.部門CD = TMP_前回棚卸.部門CD "
    
    
    '【G_棚卸F(TMP_今回棚卸)】
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT"
    xSql = xSql & " [G_棚卸F].企業CD"
    xSql = xSql & ",[G_棚卸F].店舗CD"
    xSql = xSql & ",[G_棚卸F].企業食材CD"
    xSql = xSql & ",[G_棚卸F].部門CD"
    xSql = xSql & ",ISNULL([G_棚卸F].棚卸単価,0)   AS 棚卸単価"
    If (apintTankaTani = 1) OR (apintTankaTani = 2 AND (aplngHacchuTaniUseKubun = 1 Or aplngCookTaniUseKubun = 1)) Then
        '単価単位使用区分＝1:(単価単位使用) または 単価単位使用区分＝2:(棚卸単位優先) かつ 発注単位使用区分=1または調理単位使用区分=1
        xSql = xSql & ",ISNULL([G_棚卸F].棚卸数,0)     AS 棚卸数"
        xSql = xSql & ",ISNULL([G_棚卸F].棚卸金額,0)   AS 棚卸金額"
        xSql = xSql & " FROM G_棚卸F WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_棚卸F].年月日 = ? "     '今回棚卸日
        Call xParameterList.AddVarchar(apstrKonTanaDate, 10)
    Else
        '単価単位使用区分＝2:(棚卸単位優先)
        '棚卸数：[G_中間棚卸F]にレコードが2件以上ある場合は[G_棚卸F]、1件の場合は[G_中間棚卸F]を参照する。
        xSql = xSql & ",ISNULL(CASE WHEN TMP_中間棚卸.件数 > 1 THEN [G_棚卸F].棚卸数 ELSE TMP_中間棚卸.棚卸数 END,0) AS 棚卸数"
        xSql = xSql & ",ISNULL([G_棚卸F].棚卸金額,0) AS 棚卸金額"
        xSql = xSql & ",件数 AS 中間棚卸件数"
        xSql = xSql & " FROM [G_棚卸F] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN ( " 
        xSql = xSql & "     SELECT " 
        xSql = xSql & "     COUNT(*) AS 件数 " 
        xSql = xSql & "    ,MAX(ISNULL([棚卸数],0)) AS 棚卸数 " 
        xSql = xSql & "    ,[企業CD] " 
        xSql = xSql & "    ,[店舗CD] " 
        xSql = xSql & "    ,[部門CD] " 
        xSql = xSql & "    ,[年月日] " 
        xSql = xSql & "    ,[企業食材CD] " 
        xSql = xSql & "     FROM [G_中間棚卸F] WITH(NOLOCK) " 
        xSql = xSql & "     GROUP BY " 
        xSql = xSql & "     [企業CD] " 
        xSql = xSql & "    ,[店舗CD] " 
        xSql = xSql & "    ,[部門CD] " 
        xSql = xSql & "    ,[年月日] " 
        xSql = xSql & "    ,[企業食材CD] " 
        xSql = xSql & "   ) AS TMP_中間棚卸 "
        xSql = xSql & "    ON  TMP_中間棚卸.企業CD     = G_棚卸F.[企業CD] "
        xSql = xSql & "    AND TMP_中間棚卸.店舗CD     = G_棚卸F.[店舗CD] "
        xSql = xSql & "    AND TMP_中間棚卸.部門CD     = G_棚卸F.[部門CD] "
        xSql = xSql & "    AND TMP_中間棚卸.年月日     = G_棚卸F.[年月日] "
        xSql = xSql & "    AND TMP_中間棚卸.企業食材CD = G_棚卸F.[企業食材CD] "
        xSql = xSql & " WHERE [G_棚卸F].年月日 = ? "     '今回棚卸日
        Call xParameterList.AddVarchar(apstrKonTanaDate, 10)
        xSql = xSql & "   AND TMP_中間棚卸.件数 > 0 "    'INNER JOINと同じ動きをしたいため、[G_中間棚卸F]が無いものは除外。
    End If
    xSql = xSql & ") AS TMP_今回棚卸"
    xSql = xSql & "  ON TBL_食材情報.企業CD = TMP_今回棚卸.企業CD"
    xSql = xSql & " AND TBL_食材情報.店舗CD = TMP_今回棚卸.店舗CD"
    xSql = xSql & " AND TBL_食材情報.企業食材CD = TMP_今回棚卸.企業食材CD"
    xSql = xSql & " AND TBL_食材情報.部門CD = TMP_今回棚卸.部門CD "

    
    '【SVG_棚卸分析比較表2015_仕入(仕入伝票)】
    xSql = xSql & " LEFT JOIN SVG_棚卸分析比較表2015_仕入 AS 仕入伝票 WITH(NOLOCK)"
    xSql = xSql & "  ON 仕入伝票.作成日時 = ?"
    xSql = xSql & " AND 仕入伝票.AspitID = ?"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    xSql = xSql & " AND TBL_食材情報.企業CD = 仕入伝票.企業CD "
    xSql = xSql & " AND TBL_食材情報.店舗CD = 仕入伝票.店舗CD "
    xSql = xSql & " AND TBL_食材情報.部門CD = 仕入伝票.部門CD "
    xSql = xSql & " AND TBL_食材情報.企業食材CD = 仕入伝票.企業食材CD "
    
    '【G_振替F(TMP_振替入庫)】
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT"
    xSql = xSql & " G_振替F.企業CD"
    xSql = xSql & ",G_振替F.振替先店舗CD"
    xSql = xSql & ",G_振替F.振替先部門CD"
    xSql = xSql & ",G_振替F.企業食材CD"
    xSql = xSql & ",SUM(ISNULL(G_振替F.振替数量,0)) as 振替数量"
    xSql = xSql & ",SUM(ISNULL(G_振替F.振替金額,0)) as 振替金額"
    xSql = xSql & " FROM G_振替F "
    If (apintKeihiKbn = 0) Then    '経費科目在庫計上区分＝0:(計上しない)
        xSql = xSql & " LEFT JOIN M_科目 WITH (NOLOCK) "
        xSql = xSql & " ON  G_振替F.企業CD = M_科目.企業CD "
        xSql = xSql & " AND G_振替F.科目CD = M_科目.科目CD "
        xSql = xSql & " LEFT JOIN M_企業食材 WITH (NOLOCK) "
        xSql = xSql & " ON  G_振替F.企業CD =  M_企業食材.企業CD "
        xSql = xSql & " AND G_振替F.企業食材CD = M_企業食材.企業食材CD "
        xSql = xSql & " LEFT JOIN M_大分類 WITH (NOLOCK) "
        xSql = xSql & " ON  G_振替F.企業CD   = M_大分類.企業CD "
        xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
        xSql = xSql & " LEFT JOIN M_科目 AS MDK WITH (NOLOCK) "
        xSql = xSql & " ON  M_大分類.企業CD   = MDK.企業CD "
        xSql = xSql & " AND M_大分類.科目CD = MDK.科目CD "
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget42")
    End If
    xSql = xSql & " WHERE G_振替F.振替日 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(apstrKikanFr, 10)
    Call xParameterList.AddVarchar(apstrKikanTo, 10)
    If (apintKeihiKbn = 0) Then    '経費科目在庫計上区分＝0:(計上しない)
        xSql = xSql & "AND ISNULL(M_科目.経費区分, MDK.経費区分) <> 1 "
    End If
    '--※配送部門は振替入庫を加味しない
    xSql = xSql & "AND NOT EXISTS ("
    xSql = xSql & "     SELECT * FROM M_店舗"
    xSql = xSql & "     WHERE M_店舗.企業CD = G_振替F.企業CD"
    xSql = xSql & "     AND M_店舗.店舗CD = G_振替F.振替先店舗CD"
    xSql = xSql & "     AND M_店舗.店舗区分 = 2"
    xSql = xSql & "    )"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " G_振替F.企業CD"
    xSql = xSql & ",G_振替F.振替先店舗CD"
    xSql = xSql & ",G_振替F.振替先部門CD"
    xSql = xSql & ",G_振替F.企業食材CD"
    xSql = xSql & ") AS TMP_振替入庫 "
    xSql = xSql & " ON   TBL_食材情報.企業CD = TMP_振替入庫.企業CD "
    xSql = xSql & " AND  TBL_食材情報.店舗CD = TMP_振替入庫.振替先店舗CD "
    xSql = xSql & " AND  TBL_食材情報.部門CD = TMP_振替入庫.振替先部門CD "
    xSql = xSql & " AND  TBL_食材情報.企業食材CD = TMP_振替入庫.企業食材CD "
    
    '【G_振替F(TMP_振替出庫)】
    xSql = xSql & " LEFT JOIN ("
    xSql = xSql & " SELECT"
    xSql = xSql & " G_振替F.企業CD"
    xSql = xSql & ",G_振替F.振替元店舗CD"
    xSql = xSql & ",G_振替F.振替元部門CD"
    xSql = xSql & ",G_振替F.企業食材CD"
    xSql = xSql & ",SUM(ISNULL(G_振替F.振替数量,0)) as 振替数量"
    xSql = xSql & ",SUM(ISNULL(G_振替F.振替金額,0)) as 振替金額"
    xSql = xSql & " FROM G_振替F "
    If (apintKeihiKbn = 0) Then    '経費科目在庫計上区分＝0:(計上しない)

        xSql = xSql & " LEFT JOIN S_振替伝票HF WITH (NOLOCK) "
        xSql = xSql & " ON   G_振替F.企業CD = S_振替伝票HF.企業CD "
        xSql = xSql & " AND  G_振替F.振替伝票番号 = S_振替伝票HF.振替伝票番号 "
        xSql = xSql & " LEFT JOIN M_企業食材 WITH (NOLOCK) "
        xSql = xSql & " ON  G_振替F.企業CD =  M_企業食材.企業CD "
        xSql = xSql & " AND G_振替F.企業食材CD = M_企業食材.企業食材CD "
        xSql = xSql & " LEFT JOIN M_大分類 WITH (NOLOCK) "
        xSql = xSql & " ON  M_企業食材.企業CD =  M_大分類.企業CD "
        xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
        xSql = xSql & " LEFT JOIN VM_食材分類別科目 "
        xSql = xSql & " ON   VM_食材分類別科目.企業CD = S_振替伝票HF.企業CD "
        xSql = xSql & " AND  VM_食材分類別科目.店舗CD = S_振替伝票HF.振替元店舗CD "
        xSql = xSql & " AND  VM_食材分類別科目.部門CD = S_振替伝票HF.振替元部門CD "
        xSql = xSql & " AND  VM_食材分類別科目.大分類CD = M_企業食材.大分類CD "
        xSql = xSql & " AND  VM_食材分類別科目.中分類CD = M_企業食材.中分類CD "
        xSql = xSql & " LEFT JOIN M_科目 WITH (NOLOCK) "
        xSql = xSql & " ON   M_科目.企業CD = G_振替F.企業CD "
        xSql = xSql & " AND CASE WHEN IsNull(S_振替伝票HF.振替元科目CD, G_振替F.科目CD) <> 0"
        xSql = xSql & "          THEN IsNull(S_振替伝票HF.振替元科目CD, G_振替F.科目CD)"
        xSql = xSql & "          ELSE IsNull(VM_食材分類別科目.科目CD, M_大分類.科目CD)"
        xSql = xSql & "     END = M_科目.科目CD"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget44")
    End If
    xSql = xSql & " WHERE G_振替F.振替日 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(apstrKikanFr, 10)
    Call xParameterList.AddVarchar(apstrKikanTo, 10)
    If (apintKeihiKbn = 0) Then    '経費科目在庫計上区分＝0:(計上しない)
        xSql = xSql & "AND M_科目.経費区分 <> 1 "
    End If
    '--※配送部門は振替出庫を加味しない
    xSql = xSql & "AND NOT EXISTS ("
    xSql = xSql & "     SELECT * FROM M_店舗"
    xSql = xSql & "     WHERE M_店舗.企業CD = G_振替F.企業CD"
    xSql = xSql & "     AND M_店舗.店舗CD = G_振替F.振替元店舗CD"
    xSql = xSql & "     AND M_店舗.店舗区分 = 2"
    xSql = xSql & "    )"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " G_振替F.企業CD"
    xSql = xSql & ",G_振替F.振替元店舗CD"
    xSql = xSql & ",G_振替F.振替元部門CD"
    xSql = xSql & ",G_振替F.企業食材CD"
    xSql = xSql & ") AS TMP_振替出庫 "
    xSql = xSql & " ON  TBL_食材情報.企業CD = TMP_振替出庫.企業CD "
    xSql = xSql & " AND TBL_食材情報.店舗CD = TMP_振替出庫.振替元店舗CD "
    xSql = xSql & " AND TBL_食材情報.部門CD = TMP_振替出庫.振替元部門CD "
    xSql = xSql & " AND TBL_食材情報.企業食材CD = TMP_振替出庫.企業食材CD "
    
    If apblnChkHaiki Then    '入出庫数量から廃棄数量を差し引く
        '【G_食材廃棄F(GS)】
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & " SELECT"
        xSql = xSql & " 企業CD "
        xSql = xSql & ",店舗CD "
        xSql = xSql & ",部門CD "
        xSql = xSql & ",企業食材CD "
        xSql = xSql & ",SUM(ISNULL(廃棄数量,0)) AS 廃棄数量 "
        xSql = xSql & ",SUM(ISNULL(廃棄金額,0)) AS 廃棄金額 "
        xSql = xSql & " FROM [G_食材廃棄F] WITH (NOLOCK) "
        xSql = xSql & " WHERE 廃棄日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(apstrKikanFr, 10)
        Call xParameterList.AddVarchar(apstrKikanTo, 10)
        xSql = xSql & " GROUP BY "
        xSql = xSql & " 企業CD "
        xSql = xSql & ",店舗CD "
        xSql = xSql & ",部門CD "
        xSql = xSql & " ,企業食材CD "
        xSql = xSql & " ) AS GS "
        xSql = xSql & " ON TBL_食材情報.企業CD = GS.企業CD "
        xSql = xSql & " AND TBL_食材情報.店舗CD = GS.店舗CD "
        xSql = xSql & " AND TBL_食材情報.部門CD = GS.部門CD "
        xSql = xSql & "AND TBL_食材情報.企業食材CD = GS.企業食材CD "
    End If
    
    
    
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
    xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
    xSql = xSql & " ON [M_企業仕入先].[企業CD] = TBL_食材情報.[企業CD]"
    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = MG.[業者CD]"
    
    If vintTankaCalcKbn = P_CON_TANKA_CALC_MASTER Then
    '◆単価計算区分＝マスタ単価の場合のみ
        
        '共通SQL関数用オブジェクト生成
        Set xObjArgument = New Argument_TenpoShiyoShokuzai
        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
        xObjArgument.Select_BaikaItem = True
        
        xSql = xSql & " LEFT JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TEMP_前回棚卸日マスタ単価"
        xSql = xSql & " ON  TEMP_前回棚卸日マスタ単価.企業CD = TBL_食材情報.[企業CD] "
        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.店舗CD = TBL_食材情報.[店舗CD]  "
        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.企業食材CD = TBL_食材情報.[企業食材CD] " 
        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.[開始日] <= ? "   
        xSql = xSql & " AND TEMP_前回棚卸日マスタ単価.[終了日] > ? "
        Call xParameterList.AddVarchar(apstrZenTanaDate, 10)    '前回棚卸日
        Call xParameterList.AddVarchar(apstrZenTanaDate, 10)    '前回棚卸日
        
        xSql = xSql & " LEFT JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS TEMP_今回棚卸日マスタ単価"
        xSql = xSql & " ON  TEMP_今回棚卸日マスタ単価.企業CD = TBL_食材情報.[企業CD] "
        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.店舗CD = TBL_食材情報.[店舗CD]  "
        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.企業食材CD = TBL_食材情報.[企業食材CD] " 
        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.[開始日] <= ? "   
        xSql = xSql & " AND TEMP_今回棚卸日マスタ単価.[終了日] > ? "
        
        Call xParameterList.AddVarchar(apstrKonTanaDate, 10)    '今回棚卸日
        Call xParameterList.AddVarchar(apstrKonTanaDate, 10)    '今回棚卸日
        
        
        Set xObjArgument = Nothing
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget46")
    End If
    
    
    '【M_単位(TMP_単価単位)】
    xSql = xSql & " LEFT JOIN M_単位 AS TMP_単価単位 WITH (NOLOCK) "
    xSql = xSql & " ON MG.単価単位 = TMP_単価単位.単位CD "
    '【M_単位(TMP_半製品単位)】
    xSql = xSql & " LEFT JOIN M_単位 AS TMP_半製品単位 WITH (NOLOCK) "
    xSql = xSql & " ON TBL_食材情報.本部在庫単位 = TMP_半製品単位.単位CD "
    
    
    If (apintTankaTani = 2) Then        '単価単位使用区分＝2:(棚卸単位優先)
        '【M_棚卸単位変換(MTTH)】
        xSql = xSql & " LEFT JOIN M_棚卸単位変換 AS MTTH WITH (NOLOCK)"
        xSql = xSql & " ON   TBL_食材情報.企業CD = MTTH.企業CD "
        xSql = xSql & " AND  TBL_食材情報.企業食材CD = MTTH.企業食材CD "
        xSql = xSql & " AND  IsNull(MG.業者CD, 0) = MTTH.仕入先CD "
        xSql = xSql & " AND  TBL_食材情報.配送部門CD = MTTH.配送部門CD "
        xSql = xSql & " AND  IsNull(MG.業者食材CD, '') = MTTH.業者食材CD "
        '【M_単位(TMP_棚卸単位)】
        xSql = xSql & " LEFT JOIN M_単位 AS TMP_棚卸単位 WITH (NOLOCK) "
        xSql = xSql & " ON TMP_棚卸単位.単位CD = MTTH.変換後単価単位  "
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget47")
    End If
    
    '【G_在庫履歴F(在庫履歴_前回)】
    xSql = xSql & " LEFT JOIN [G_在庫履歴F] AS 在庫履歴_前回 WITH(NOLOCK)"
    xSql = xSql & " ON 在庫履歴_前回.[企業CD] = TBL_食材情報.[企業CD]"
    xSql = xSql & " AND 在庫履歴_前回.[店舗CD] = TBL_食材情報.[店舗CD]"
    xSql = xSql & " AND 在庫履歴_前回.[部門CD] = TBL_食材情報.[部門CD]"
    xSql = xSql & " AND 在庫履歴_前回.[企業食材CD] = TBL_食材情報.[企業食材CD]"
    xSql = xSql & " AND 在庫履歴_前回.[年月] = ?"
    Call xParameterList.AddVarchar(xZenTanaYM, 7)    '前回棚卸日の年月
    '【G_在庫履歴F(在庫履歴_今回)】
    xSql = xSql & " LEFT JOIN [G_在庫履歴F] AS 在庫履歴_今回 WITH(NOLOCK)"
    xSql = xSql & " ON 在庫履歴_今回.[企業CD] = TBL_食材情報.[企業CD]"
    xSql = xSql & " AND 在庫履歴_今回.[店舗CD] = TBL_食材情報.[店舗CD]"
    xSql = xSql & " AND 在庫履歴_今回.[部門CD] = TBL_食材情報.[部門CD]"
    xSql = xSql & " AND 在庫履歴_今回.[企業食材CD] = TBL_食材情報.[企業食材CD]"
    xSql = xSql & " AND 在庫履歴_今回.[年月] = ?"
    Call xParameterList.AddVarchar(xKonTanaYM, 7)    '今回棚卸日の年月
    
    
    
    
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
    '*********************************************
    '*●ここで、部門計を出力するかどうかで集計を行う
    '*********************************************
    xSql = xSql & " GROUP BY"
    xSql = xSql & " BASE_TABLE.企業CD"
    xSql = xSql & ",BASE_TABLE.店舗CD"
    If apblnOutputBumon Then
        xSql = xSql & ",BASE_TABLE.部門CD"
        xSql = xSql & ",BASE_TABLE.部門名称"
    End If
    xSql = xSql & ",BASE_TABLE.大分類CD"
    xSql = xSql & ",BASE_TABLE.大分類名称"
    xSql = xSql & ",BASE_TABLE.中分類CD"
    xSql = xSql & ",BASE_TABLE.中分類名称"
    xSql = xSql & ",BASE_TABLE.企業食材CD"
    xSql = xSql & ",BASE_TABLE.企業食材名称"
    xSql = xSql & ",BASE_TABLE.単位名称"
    xSql = xSql & ",BASE_TABLE.消費税区分"
    xSql = xSql & ",BASE_TABLE.新消費税区分"
    xSql = xSql & ",BASE_TABLE.新消費税区分開始日"
    xSql = xSql & ",BASE_TABLE.消費税率区分"
    xSql = xSql & ",BASE_TABLE.消費税端数処理区分"
    
    '○HAVING句
    xSql = xSql & " HAVING ("
    xSql = xSql & "     SUM(BASE_TABLE.前回棚卸数) <> 0"
    xSql = xSql & "  OR SUM(BASE_TABLE.今回棚卸数) <> 0"
    xSql = xSql & "  OR SUM(BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数) <> 0"
    xSql = xSql & ")"
    If apblnShowOnlyNotInput Then       '今回棚卸未入力の食材のみ表示
        xSql = xSql & " AND MIN(BASE_TABLE.今回棚卸未入力) = 1"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget67")
    End If
    If apblnShowOnlyInputted Then       '今回未入力の食材を含まない
        xSql = xSql & " AND MIN(BASE_TABLE.今回棚卸未入力) <> 1"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget68")
    End If
    If apblnShowOnlyNumMinus Then       '使用数量がマイナスの食材のみ表示
        xSql = xSql & " AND SUM(BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数) < 0"
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget69")
    End If
    If apblnShowOnlyDiffTanka Then      '前回単価と今回単価の差が？？％より大きい食材のみ表示
        '今回単価 > 前回単価の場合：前回単価=0 or (今回単価/前回単価) - 1 > apintDiffRate / 100
        '今回単価 <= 前回単価の場合：今回単価=0 or (前回単価/今回単価) - 1 > apintDiffRate / 100
        xSql = xSql & " AND (CASE WHEN MAX(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & ") > MAX(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & ")"
        xSql = xSql & "          THEN CASE WHEN MAX(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & ") = 0 THEN ?"
        Call xParameterList.AddInteger(apintDiffRate +1)   '指定％+1(前回単価=0の場合は必ず対象に含まれるようにする)
        xSql = xSql & "                    ELSE (MAX(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & ")/MAX(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & ")) - 1"
        xSql = xSql & "                    END"
        '今回、前回ともに単価0の場合は対象外
        xSql = xSql & "          ELSE CASE WHEN MAX(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & ") = 0 AND MAX(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & ") = 0 THEN 0"
        xSql = xSql & "                    WHEN MAX(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & ") = 0 AND MAX(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & ") > 0 THEN ?"
        Call xParameterList.AddInteger(apintDiffRate +1)   '指定％+1(前回単価>0かつ今回単価=0の場合は必ず対象に含まれるようにする)
        xSql = xSql & "                    ELSE (MAX(" & afCreateSQL_GetBaseTableTanka("前回単価",xZenTanaYM,xShimeNextYM,xParameterList) & ")/MAX(" & afCreateSQL_GetBaseTableTanka("今回単価",xKonTanaYM,xShimeNextYM,xParameterList) & ")) - 1"
        xSql = xSql & "                    END"
        xSql = xSql & "          END) > ?"
        Call xParameterList.AddMoney(apintDiffRate/100)    '指定％/100
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget70")
    End If
    
    Call csSQLMonitorLog("ajax_kick_zaikoTankaBatch.asp", "afCreateWZaikoTankaCalculateTarget1", xSql, xParameterList)
    
    xParameterList.CommandTimeout = 120 'タイムアウト時間延長
    'INSERT実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateWZaikoTankaCalculateTarget(ajax_kick_zaikoTankaBatch.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        apintResult = SQL_NG
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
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
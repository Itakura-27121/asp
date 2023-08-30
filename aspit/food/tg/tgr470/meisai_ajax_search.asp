<%@ Language=VBScript %>
<% Option Explicit %>
<%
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
<!--#INCLUDE FILE="../../../food/common/svfaccessor.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../tgr470/const.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.6   No.14_045 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 17.4.18 回転数の桁数処理修正 by 末永 
'*              : Rev 19.10.30 No.19_037 棚卸変換倍率の計算式変更(s-957) by 力久 
'*              : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 19.12.23 No.66  【保守】棚卸分析比較表棚卸数表示不具合 by 力久 
'*              : Rev 20.6.8   No.155 棚卸分析比較表の数量表示(help-5603) by 川村
'*              : Rev 21.9.17  No.288 【保守対応】棚卸分析比較表 評価単価(help-7057) by 鈴木
'*              : Rev 21.10.28 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************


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
    
    Call csMonitorLog("meisai_ajax_search.asp", "START")
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Call csOutputLogTxt(err.number, "(meisai_ajax_search.asp):セッションチェックエラー", "Error", SESSION("PROCID"))
        Response.End
    End If
    
    
    '----------------------------------------------
    ' セッション/システム値を取得、変数初期化
    '----------------------------------------------
    '
    apstrSysDate      = cfSetDatetime()
    aplngTenpoCd      = Trim(CStr(Session("wk_BrcCD")))       '店舗CD
    
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Call asGetParameters_MeisaiSearch()
    
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Call csOutputLogTxt(err.number, "(meisai_ajax_search.asp):DB接続エラー", "Error", xstrPGID)
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateResponse()
    
    Call csMonitorLog("meisai_ajax_search.asp", "END" & vbCrLf)
    
    
Sub asGetParameters_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asGetParameters_MeisaiSearch()
'*  機能概要    : パラメータ取得処理処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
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


Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : ★ コピー先：afInsertWork_ZaikoTankaWorkData
'*              : ★ 以下の点以外、コピー元とロジックが変わらないこと！！
'*              :    ・ワーク登録先   ：[SVG_棚卸分析比較表]
'*  更新履歴    : Rev 15.2.6   新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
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

    Call csMonitorLog("meisai_ajax_search.asp", "asMain_MeisaiSearch")

    If apblnConst_DebugMode Then
        Dim xTemp
        xTemp = ""
        xTemp = xTemp & "apintDispMode=" & apintDispMode
        xTemp = xTemp & ",apintWkCreate=" & apintWkCreate
        xTemp = xTemp & ",apintAddJyoken=" & apintAddJyoken
        xTemp = xTemp & ",apintBumonMode=" & apintBumonMode
        Call csOutputLogDebug("asMain_MeisaiSearch(meisai_ajax_search.asp)", xTemp, apblnConst_DebugMode)
    End If
    xCreateDateTime = cfFormatDateTime(Now)
    
    '操作監視履歴(検索開始)
    If PG_KANSHI="ON" Then
        Call cfSrchWriteLog_Param(xCreateDateTime)
    End If
    
    
    'Wk作成ﾌﾗｸﾞがONの場合のみWk作成処理を実施
    If apintWkCreate = 1 Then
        '----------------------------------------------
        ' 処理対象企業、店舗の設定
        '----------------------------------------------
        If Not afSetOutputKigyoTenpo() Then
            Call asErrEnd()
        End If
        
        '----------------------------------------------
        ' M_ｺﾝﾄﾛｰﾙから税率の取得
        '----------------------------------------------
        If Not(afGetControlM()) Then
            Call asErrEnd()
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
                    Call asErrEnd()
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
                
                '----------------------------------------------
                ' ワークテーブルのデータ作成
                '----------------------------------------------
                '仕入実績データを事前にワークに登録(▼レスポンス対応)
                If Not afMakeWk_ShiireData(xlngLoopKigyoCd, xstrLoopTenpoCd) Then
                    Call asErrEnd()
                End If
                
                '検索データをワークにINSERT
                If apintTankaCalcKbn <> P_CON_TANKA_CALC_MASTER And apintTankaCalcKbn_Hanseihin = P_CON_TANKA_CALC_KUBUN_HAN_MASTER Then
                    '通常食材と半製品で単価計算区分が異なるため、別々にワークINSERT
                    '①通常食材
                    If Not afMakeWk_Meisai(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "0") Then
                        Call asErrEnd()
                    End If
                    '②半製品
                    If Not afMakeWk_Meisai(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, P_CON_TANKA_CALC_MASTER, "1") Then
                        Call asErrEnd()
                    End If
                Else
                    '通常食材と半製品を一括でワークINSERT
                    If Not afMakeWk_Meisai(xlngLoopKigyoCd, xstrLoopTenpoCd, xstrKessanD, xintGetudoFlg, apintTankaCalcKbn, "") Then
                        Call asErrEnd()
                    End If
                End If
                
                '検索データをワークのUPDATE
                If Not afUpdateWk_Meisai() Then
                    Call asErrEnd()
                End If
            
            End If
            
        Next
        
        If apblnOutputChuBunrui Then
            '----------------------------------------------
            ' 中分類計のデータ作成
            '----------------------------------------------
            If Not(afMakeWk_Chubunrui()) Then
                Call asErrEnd()
            End If
        End If
        
        If apblnOutputDaiBunrui Then
            '----------------------------------------------
            ' 大分類計のデータ作成
            '----------------------------------------------
            If Not(afMakeWk_Daibunrui()) Then
                Call asErrEnd()
            End If
        End If
        
        
        '----------------------------------------------
        ' 合計のデータ作成
        '----------------------------------------------
        If Not(afMakeWk_Gokei()) Then
            Call asErrEnd()
        End If
    End If
    
    '--------------------------------------------------------
    ' 主処理
    '--------------------------------------------------------
    Select Case apintDispMode
    Case 1 '明細表示
        Select Case apintTenpoKbn
        Case 0  '店舗ログイン時
            apstrSelectTenpoCd = Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & aplngTenpoCd, 4)
        Case 1  '本部ログイン時
            'セレクトボックス用店舗データ取得
            If Not(afGetTenpoData) Then
                Call asErrEnd()
            End If
        End Select
        If apblnOutputBumon Then        '部門計を出力
            If Not(afGetBumonData()) Then
                Call asErrEnd()
            End If
        End If
        
        'ＦＣジー・ＦＣザーの場合は表示企業名称を取得
        If (apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER) Then
            If Not(afGetKigyoNm(Left(apstrSelectTenpoCd, 8))) Then
                Call asErrEnd()
            End If
        End If
        '明細データ取得処理
        If Not afGetWorkDataList() Then
            Call asErrEnd()
        End If
        '操作監視履歴(検索終了)
        If PG_KANSHI="ON" Then
            Call cfSrchWriteEndLog_Param(xCreateDateTime)
        End If
    Case 2 '帳票出力
        '存在チェック
        apstrSql = afCreateReportSql()
        apintResult = cfIsExistData_Param(apstrSql, Nothing, "asMain_MeisaiSearch(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case apintResult
        Case SQL_NG, SQL_DATA_NONE
            Call asErrEnd()
        Case Else
            'SQL_SUCCESS
            '帳票出力処理
            Call asCreateReportPdf()
        End Select
        
        '操作監視履歴(検索終了)
        If (bRunSuccess And PG_KANSHI="ON") Then
            Call cfSrchWriteEndLog_Param(xCreateDateTime)
        End If
    End Select
    
End Sub


Sub asCreateResponse()
'************************************************************************
'*  関数名      : Sub asCreateResponse()
'*  機能概要    : 返却データ作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    If apintDispMode = 1 Then
        '【1：明細表示】
        '部門セレクト変更時は、検索部は再表示なし
        If apintBumonMode = 0 Then
            '検索表示部作成
            Call asCreateHtml_Kensaku()
        End If
        
        '明細作成
        Call asCreateHtml_Table()
    Else
        '【2：帳票表示】
        Call asCreateHtml_Pdf()
    End If
    
End Sub


Sub asErrEnd()
'************************************************************************
'*  関数名      : Sub asErrEnd()
'*  機能概要    : エラー時の後処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Call csOutputLogDebug("asErrEnd(meisai_ajax_search.asp)", "apintResult=" & apintResult, apblnConst_DebugMode)
On Error Resume Next
    
    Call cfCloseDatabase
    
    Call csMonitorLog("meisai_ajax_search.asp", "asErrEnd" & vbCrLf)
    
    Select Case apintResult
    Case SQL_NG 'エラー発生
        Response.Clear()
        Response.Write("err")
        Response.End
    Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
        Response.Clear()
        Response.Write("data_none")
        Response.End
    End Select
    
    
End Sub



'******
'*----- メイン処理用サブルーチン
'******

Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名      : Function afSetOutputKigyoTenpo()
'*  機能概要    : 出力対象企業/店舗の設定
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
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


Function afGetControlM()
'************************************************************************
'*  関数名      : Function afGetControlM()
'*  機能概要    : M_ｺﾝﾄﾛｰﾙから税率関連項目の取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

    afGetControlM = False

    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [旧消費税率]"
    xSql = xSql & ",[新消費税率]"
    xSql = xSql & ",[旧軽減税率]"
    xSql = xSql & ",[新軽減税率]"
    xSql = xSql & ",[新消費税開始日]"
    xSql = xSql & " FROM [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [ID] = 1"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetControlM(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apcurOldStandardTaxRate  = CCur(xData(0,0))
        apcurNewStandardTaxRate  = CCur(xData(1,0))
        apcurOldReducedTaxRate   = CCur(xData(2,0))
        apcurNewReducedTaxRate   = CCur(xData(3,0))
        apstrNewTaxRateStartDate = CStr(xData(4,0))
    Case Else
        'エラー
        Exit Function
    End Select

    afGetControlM = True

End Function


Function afGetZaikoCtlM(pKigyoCd)
'************************************************************************
'*  関数名      : Function afGetZaikoCtlM
'*  機能概要    : 在庫コントロールマスタからデータを取得する
'*  引数        : pKigyoCd:企業コード
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 19.10.30 No.19_037 棚卸変換倍率の計算式変更(s-957) by 力久 
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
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

Function afMakeWk_ShiireData(ByVal vKigyoCd, ByVal vTenpoCd) 
'************************************************************************
'*  関数名      : Function afMakeWk_ShiireData()
'*  機能概要    : 仕入実績データのワーク作成
'*  引数        : ByVal vKigyoCd:企業コード
'*              : ByVal vTenpoCd:店舗コード
'*  戻り値      : True:成功 False:失敗
'*  備考        : レスポンス対応のため事前に仕入データを[SVG_棚卸分析比較表2015_仕入]に登録
'*  更新履歴    : Rev 15.2.6   新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
Dim xIdx
Dim xTmpArray
Dim xTmpSql

    afMakeWk_ShiireData = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_ShiireData1")
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "INSERT INTO [SVG_棚卸分析比較表2015_仕入] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[仕入数量]"
    xSql = xSql & ",[店舗仕入金額]"
    xSql = xSql & ",[店舗仕入金額_出力用]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS 作成日時"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    xSql = xSql & ",? AS AspitID"
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    xSql = xSql & ",TBL_仕入伝票.[企業CD] "
    xSql = xSql & ",TBL_仕入伝票.[店舗CD] "
    xSql = xSql & ",TBL_仕入伝票.[部門CD] "
    xSql = xSql & ",TBL_仕入伝票.[企業食材CD] "
    xSql = xSql & ",SUM(TBL_仕入伝票.[仕入数量]) AS 仕入数量"
    xSql = xSql & ",SUM(TBL_仕入伝票.[店舗仕入金額]) AS 店舗仕入金額"
    xSql = xSql & ",SUM(TBL_仕入伝票.[店舗仕入金額_出力用]) AS 店舗仕入金額_出力用"
    
    '【S_仕入伝票HF＆MF(仕入伝票)】
    xSql = xSql & " FROM ("
    xSql = xSql & " SELECT"
    xSql = xSql & " SH.[企業CD]"
    xSql = xSql & ",SH.[店舗CD]"
    xSql = xSql & ",SH.[部門CD]"
    xSql = xSql & ",SM.[企業食材CD]"
    xSql = xSql & ",ISNULL(CASE WHEN SH.[伝票区分] <> 1 THEN SM.[仕入数量] ELSE - 1 * SM.[仕入数量] END,0) AS 仕入数量"
    xSql = xSql & ",ISNULL(CASE WHEN SH.[伝票区分] <> 1 THEN SM.[店舗仕入金額] ELSE - 1 * SM.[店舗仕入金額] END,0) AS 店舗仕入金額"
    If apintTaxIncludedDisplay = 2 Then
        xSql = xSql & ",ISNULL(CASE WHEN SH.[伝票区分] = 1 THEN -1 ELSE 1 END * "
        xSql = xSql & "(CASE WHEN (CASE WHEN SH.[精算仕入日] >= [M_業者企業食材].[新消費税区分開始日] THEN [M_業者企業食材].[新消費税区分] ELSE [M_業者企業食材].[消費税区分] END) = 1"
        xSql = xSql & " THEN dbo.fn_金額計算_整数端数処理(SM.[店舗税抜単価] * SM.[仕入数量], [M_企業仕入先].[合計端数桁数], [M_企業仕入先].[合計端数処理区分])"
        xSql = xSql & " ELSE SM.[店舗仕入金額]"
        xSql = xSql & " END), 0) AS 店舗仕入金額_出力用"
    Else
        xSql = xSql & ",ISNULL(CASE WHEN SH.[伝票区分] = 1 THEN -1 ELSE 1 END * SM.[店舗仕入金額],0) AS 店舗仕入金額_出力用"
    End If
    xSql = xSql & " FROM [S_仕入伝票HF] AS SH WITH (NOLOCK)"
    xSql = xSql & " LEFT JOIN [S_仕入伝票MF] AS SM WITH (NOLOCK)"
    xSql = xSql & "  ON SH.[企業CD] = SM.[企業CD]"
    xSql = xSql & " AND SH.[企業伝票番号] = SM.[企業伝票番号]"
    If apintTaxIncludedDisplay = 2 Then
        xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH(NOLOCK)"
        xSql = xSql & " ON [M_業者企業食材].[企業CD] = SH.[企業CD]"
        xSql = xSql & " AND [M_業者企業食材].[業者CD] = SH.[仕入先CD]"
        xSql = xSql & " AND [M_業者企業食材].[業者食材CD] = SM.[業者食材CD]"
        xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業仕入先].[企業CD] = SH.[企業CD]"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = SH.[仕入先CD]"
    End If
    '--検索条件の絞込用
    xSql = xSql & " LEFT JOIN [M_企業食材] WITH (NOLOCK) "
    xSql = xSql & " ON  SM.[企業CD] = [M_企業食材].[企業CD]"
    xSql = xSql & " AND SM.[企業食材CD] = [M_企業食材].[企業食材CD] "
    If (apintKeihiKbn = 0) Then    '経費科目在庫計上区分＝0:(計上しない)
        '--経費科目判断用
        xSql = xSql & " LEFT JOIN [M_科目] AS SHK WITH (NOLOCK) "
        xSql = xSql & " ON SH.[企業CD] = SHK.[企業CD] "
        xSql = xSql & " AND SH.[科目CD] = SHK.[科目CD] "
        xSql = xSql & " LEFT JOIN [M_大分類] WITH (NOLOCK) "
        xSql = xSql & " ON  SM.[企業CD] = [M_大分類].[企業CD] "
        xSql = xSql & " AND [M_企業食材].[大分類CD] = [M_大分類].[大分類CD] "
        xSql = xSql & " LEFT JOIN [M_科目] AS MDK WITH (NOLOCK) "
        xSql = xSql & " ON  [M_大分類].[企業CD] = MDK.[企業CD] "
        xSql = xSql & " AND [M_大分類].[科目CD] = MDK.[科目CD] "
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_ShiireData2")
    End If
    
    '〇WHERE句
    '企業CD
    xSql = xSql & " WHERE SH.[企業CD] = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)
    
    '店舗CD
    xTmpArray = Split(vTenpoCd, ",")
    For xIdx = 0 To UBound(xTmpArray)
        If (xIdx = 0) Then
            xTmpSql = "?"
        Else
            xTmpSql = xTmpSql & ",?"
        End If
        Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
    Next
    xSql = xSql & " AND SH.[店舗CD] in (" & xTmpSql & ")"
    
    '対象期間
    xSql = xSql & " AND SH.[精算仕入日] BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(apstrKikanFr, 10)
    Call xParameterList.AddVarchar(apstrKikanTo, 10)
    
    '伝票区分(消費税端数調整伝票(=2)は取得しない)
    xSql = xSql & " AND SH.[伝票区分] <> 2"
    
    
    '食材大分類CD
    IF (aplngSelDaibunrui <> 0) Then
        xSql = xSql & " AND [M_企業食材].[大分類CD] = ? "
        Call xParameterList.AddNumeric(aplngSelDaibunrui, 4, 0)
    End If
    
    '食材中分類CD
    IF (aplngSelChubunrui <> 0) Then
        xSql = xSql & " AND [M_企業食材].[中分類CD] = ? "
        Call xParameterList.AddNumeric(aplngSelChubunrui, 4, 0)
    End If
    
    '食材コード
    Select Case apintRdoShokuzai
    Case 0
        '[値指定]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND SM.[企業食材CD] = ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
           Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai52")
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
            xSql = xSql & " AND SM.[企業食材CD] in (" & xTmpSql & ")"
        End If
    Case 2
        '[前方一致]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND SM.[企業食材CD] LIKE ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF & "%", 14)
        End If
    Case 3
        '[範囲指定]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND SM.[企業食材CD] >= ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
        End If
        IF (aplngShokuzaiCdT <> "") Then
           xSql = xSql & " AND SM.[企業食材CD] <= ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdT, 13)
        End If
    End Select
    
    '食材名称
    IF (aplngShokuzaiNm <> "") Then
        xSql = xSql & " AND [M_企業食材].[企業食材名称] LIKE ? "
        Call xParameterList.AddVarchar("%" & aplngShokuzaiNm & "%", 52)
    End If
    
    '経費科目での絞込
    If (apintKeihiKbn = 0) Then    '経費科目在庫計上区分＝0:(計上しない)
        xSql = xSql & " AND ISNULL(SHK.経費区分,MDK.経費区分) <> 1"
    End If
    
    xSql = xSql & ") AS TBL_仕入伝票"
    xSql = xSql & " GROUP BY "
    xSql = xSql & " TBL_仕入伝票.企業CD"
    xSql = xSql & ",TBL_仕入伝票.店舗CD"
    xSql = xSql & ",TBL_仕入伝票.部門CD"
    xSql = xSql & ",TBL_仕入伝票.企業食材CD"
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMakeWk_ShiireData", xSql, xParameterList)
    
    'INSERT実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_ShiireData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        apintResult = SQL_NG
        Exit Function
    End If
    
    
    
    afMakeWk_ShiireData = True

End Function

Function afMakeWk_Meisai(ByVal pKigyoCd, ByVal pTenpoCd, ByVal vstrKessanD, ByVal vintGetudoFlg, ByVal vintTankaCalcKbn, ByVal vstrHanseihinKbn)
'************************************************************************
'*  関数名      : Function afMakeWk_Meisai()
'*  機能概要    : ワークテーブル作成
'*  引数        : ByVal pKigyoCd         : 企業コード
'*              : ByVal pTenpoCd         : 店舗コード
'*              : ByVal vstrKessanD      : 決算日
'*              : ByVal vintGetudoFlg    : 月度フラグ
'*              : ByVal vintTankaCalcKbn : 単価計算区分
'*              : ByVal vstrHanseihinKbn : 半製品区分
'*  戻り値      : True:成功 False:失敗
'*  備考        : ★ コピー先：afCreateWZaikoTankaCalculateTarget
'*              : ★ ワークへの登録対象がコピー先と差異がないこと！！
'*  更新履歴    : Rev ??.??.??
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************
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

    
    afMakeWk_Meisai = false
    
    Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai1")
    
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai3")
    Else
        '※複数部門のデータを集計する場合、全ての部門で未入力の場合に「未」が表示される
        xSql = xSql & ",CASE WHEN SUM(BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数) < 0 THEN '？'"
        xSql = xSql & "      WHEN MIN(BASE_TABLE.今回棚卸未入力) = 1 THEN '未'"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai4")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai8")
    Else
        xSql = xSql & ",0 AS 大分類CD"
        xSql = xSql & ", '' AS 大分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai9")
    End If
    If apblnOutputChuBunrui Then    '中分類計を出力
        xSql = xSql & ",TBL_食材情報.中分類CD"
        xSql = xSql & ",MC.中分類名称 AS 中分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai10")
    Else
        xSql = xSql & ",0 AS 中分類CD"
        xSql = xSql & ",'' AS 中分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai11")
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
    
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai12")
        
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
        
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai13")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai14")
    End Select
    
    
    '<今回単価>
    Select Case vintTankaCalcKbn
    Case P_CON_TANKA_CALC_LAST_SHIIRE    '◆単価計算区分＝最終仕入単価◆
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai15")
        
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
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai16")
        End If
        xSql = xSql & ",2) AS 今回単価"
        

    Case P_CON_TANKA_CALC_MONTH_AVG '◆単価計算区分＝月別総平均単価◆
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai17")
        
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
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai18")
        End If
        xSql = xSql & ",2) AS 今回単価"
        
    Case P_CON_TANKA_CALC_MASTER    '◆単価計算区分＝マスタ単価◆
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai19")
        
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
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai20")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai22")
        
        '--単位
        xSql = xSql & ",ISNULL(TMP_単価単位.単位名称,TMP_半製品単位.単位名称) AS 単位名称"
        '--前回棚卸数
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & "," & afCreateSQL_TheoreticalValue(0, xShimeNextYM, xZenTanaYM, xParameterList) & " AS 前回棚卸数"
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai23")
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
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai24")
        End If
        xSql = xSql & ",3) AS 対象期間入荷"
        '--対象期間入荷金額
        xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額,0)" 
        xSql = xSql & "+ISNULL(TMP_振替入庫.振替金額,0)"
        xSql = xSql & "-ISNULL(TMP_振替出庫.振替金額,0)"
        If apblnChkHaiki Then
            xSql = xSql & "-ISNULL(GS.廃棄金額,0) "
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai25")
        End If
        xSql = xSql & " AS 対象期間入荷金額"
        '--今回棚卸数
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '<未入力食材を理論値で表示する場合>
            xSql = xSql & "," & afCreateSQL_TheoreticalValue(1, xShimeNextYM, xKonTanaYM, xParameterList) & " AS 今回棚卸数"
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai26")
        Else
            xSql = xSql & ",ROUND(ISNULL(TMP_今回棚卸.棚卸数,0),3) AS 今回棚卸数"
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai27")
        End If

    Else
        '単価単位使用区分＝2:(棚卸単位優先)
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai28")
        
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
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai29")
            Else
                xSql = xSql & ",ROUND(ISNULL(ISNULL(TMP_前回棚卸.棚卸数 * MTTH.変換倍率, TMP_前回棚卸.棚卸数), 0), 3) AS 前回棚卸数"
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai30")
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
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai29")
            Else
                xSql = xSql & ",CASE WHEN TMP_前回棚卸.中間棚卸件数 > 1 THEN"
                xSql = xSql & "  ROUND(ISNULL(ISNULL(TMP_前回棚卸.棚卸数 * MTTH.変換倍率, TMP_前回棚卸.棚卸数), 0), 3) "
                xSql = xSql & " ELSE "
                xSql = xSql & "  ROUND(ISNULL(TMP_前回棚卸.棚卸数,0),3)"
                xSql = xSql & " END AS 前回棚卸数"
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai30")
            End If
        End If
        '--対象期間入荷
        xSql = xSql & ",ROUND("
        xSql = xSql & "(ISNULL(仕入伝票.仕入数量,0)"
        xSql = xSql & "+ISNULL(TMP_振替入庫.振替数量,0)"
        xSql = xSql & "-ISNULL(TMP_振替出庫.振替数量,0)"
        If apblnChkHaiki Then
            xSql = xSql & "-ISNULL(GS.廃棄数量,0) "
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai31")
        End If
        xSql = xSql & ") * ISNULL(MTTH.変換倍率,1) "
        xSql = xSql & ",3) AS 対象期間入荷"
        '--対象期間入荷金額
        xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額,0)"
        xSql = xSql & "+ISNULL(TMP_振替入庫.振替金額,0)"
        xSql = xSql & "-ISNULL(TMP_振替出庫.振替金額,0)"
        If apblnChkHaiki Then
            xSql = xSql & "-ISNULL(GS.廃棄金額,0) "
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai33")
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
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai34")
            Else
                xSql = xSql & ",ROUND(ISNULL(ISNULL(TMP_今回棚卸.棚卸数 * MTTH.変換倍率, TMP_今回棚卸.棚卸数),0),3) AS 今回棚卸数"
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai35")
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
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai34")
            Else
                xSql = xSql & ",CASE WHEN TMP_今回棚卸.中間棚卸件数 > 1 THEN"
                xSql = xSql & "  ROUND(ISNULL(ISNULL(TMP_今回棚卸.棚卸数 * MTTH.変換倍率, TMP_今回棚卸.棚卸数),0),3)"
                xSql = xSql & " ELSE "
                xSql = xSql & "  ROUND(ISNULL(TMP_今回棚卸.棚卸数,0),3)"
                xSql = xSql & " END AS 今回棚卸数"
                Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai35")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai36")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai42")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai44")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai46")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai47")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai49")
    End If
    
    '食材大分類CD
    IF (aplngSelDaibunrui <> 0) Then
        xSql = xSql & " AND TBL_食材情報.大分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelDaibunrui, 4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai50")
    End If
    
    '食材中分類CD
    IF (aplngSelChubunrui <> 0) Then
        xSql = xSql & " AND TBL_食材情報.中分類CD = ? "
        Call xParameterList.AddNumeric(aplngSelChubunrui, 4, 0)
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai51")
    End If
    
    '食材コード
    Select Case apintRdoShokuzai
    Case 0
        '[値指定]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD = ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
           Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai52")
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
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai53")
        End If
    Case 2
        '[前方一致]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD LIKE ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF & "%", 14)
           Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai54")
        End If
    Case 3
        '[範囲指定]
        IF (aplngShokuzaiCdF <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD >= ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdF, 13)
           Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai55")
        End If
        IF (aplngShokuzaiCdT <> "") Then
           xSql = xSql & " AND TBL_食材情報.企業食材CD <= ? "
           Call xParameterList.AddVarchar(aplngShokuzaiCdT, 13)
           Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai56")
        End If
    End Select
    
    '食材名称
    IF (aplngShokuzaiNm <> "") Then
        xSql = xSql & " AND TBL_食材情報.企業食材名称 LIKE ? "
        Call xParameterList.AddVarchar("%" & aplngShokuzaiNm & "%", 52)
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai57")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai67")
    End If
    If apblnShowOnlyInputted Then       '今回未入力の食材を含まない
        xSql = xSql & " AND MIN(BASE_TABLE.今回棚卸未入力) <> 1"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai68")
    End If
    If apblnShowOnlyNumMinus Then       '使用数量がマイナスの食材のみ表示
        xSql = xSql & " AND SUM(BASE_TABLE.前回棚卸数 + BASE_TABLE.対象期間入荷 - BASE_TABLE.今回棚卸数) < 0"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai69")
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
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai70")
    End If
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMakeWk_Meisai1", xSql, xParameterList)
    
    xParameterList.CommandTimeout = 120 'タイムアウト時間延長
    'INSERT実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        apintResult = SQL_NG
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afMakeWk_Meisai = True
    
End Function


Function afUpdateWk_Meisai()
'************************************************************************
'*  関数名      : Function afUpdateWk_Meisai()
'*  機能概要    : ワークテーブル更新
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev ??.??.??
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM
    
    afUpdateWk_Meisai = False
    
    Set xParameterList = New ParameterList
    
    '----------------------------------------------
    ' 各種名称をUPDATEで登録
    '----------------------------------------------
    '帳票表示設定を取得
    If Not cfGetRptDispConf(Session("wk_ComCD"), Session("wk_BrcCD"), Session("wk_ComType"), "SVG_棚卸分析比較表", "企業CD", "店舗CD" _
                        , xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
                        , xstrItemTenpoNM, False) Then
        Exit Function
    End If
    
    'SQL生成
    xParameterList.Clear
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET"
    xSql = xSql & " [企業CDL] = " & xstrItemKigyoCD_L
    xSql = xSql & ",[企業名称L] = " & xstrItemKigyoNM_L
    xSql = xSql & ",[企業名称R] = " & xstrItemKigyoDisp_R
    xSql = xSql & ",[店舗名称] = " & xstrItemTenpoNM
    xSql = xSql & " FROM [SVG_棚卸分析比較表]"
    xSql = xSql & xstrJoinSql
    xSql = xSql & " WHERE [SVG_棚卸分析比較表].[作成日時] = ?"
    xSql = xSql & " AND [SVG_棚卸分析比較表].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)

    'UPDATE実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        apintResult = SQL_NG
        Exit Function
    End If
    
    
    '----------------------------------------------
    ' 明細罫線フラグの更新
    '----------------------------------------------
    Dim xstrDirection   '表示順(ASC or DESC)
    
    Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai79")
    xParameterList.Clear
    xSql = ""
    xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET"
    xSql = xSql & " [明細罫線フラグ] = CASE TMP.明細カウント % 3 WHEN 0 THEN 1 ELSE 0 END"
    xSql = xSql & ",[改ページキー] = TMP.改ページキー"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[中分類CD]"
    xSql = xSql & ",[企業食材CD]"
    If apblnOutputBumon Then        '部門計出力が有効
        xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) + RIGHT('0000' + CONVERT(Varchar,部門CD), 4) AS 改ページキー"
        Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai80")
    Else
        xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
        Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai81")
    End If
    xSql = xSql & ",RANK() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[中分類CD]"
    xSql = xSql & " ORDER BY"
    '表示順(0:食材コード, 1:使用量(金額), 2:回転数, 3:今回棚卸金額, 4:今回単価)
    xstrDirection = cfIIf(apintDirection = P_CON_DIRECTION_ASC, "ASC", "DESC")
    Select Case apintRdoOrder
        Case P_CON_ORDER_SHOKUZAI_CODE
            xSql = xSql & " 企業食材CD " & xstrDirection
            Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai82")
        Case P_CON_ORDER_USE_KINGAKU
            xSql = xSql & " 実際使用金額 " & xstrDirection
            xSql = xSql & ",企業食材CD"
            Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai83")
        Case P_CON_ORDER_KAITENSU
            xSql = xSql & " 回転数 "  & xstrDirection
            xSql = xSql & ",企業食材CD"
            Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai84")
        Case P_CON_ORDER_TANAOROSHI_KINGAKU
            xSql = xSql & " 今回棚卸金額 "  & xstrDirection
            xSql = xSql & ",企業食材CD"
            Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai85")
        Case P_CON_ORDER_TANAOROSHI_TANKA
            xSql = xSql & " 今回単価 "  & xstrDirection
            xSql = xSql & ",企業食材CD"
            Call csMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai86")
    End Select
    xSql = xSql & ") AS 明細カウント"
    xSql = xSql & " FROM [SVG_棚卸分析比較表]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    xSql = xSql & " AND [大分類計フラグ] = 0"
    xSql = xSql & " AND [中分類計フラグ] = 0"
    xSql = xSql & " AND [合計フラグ] = 0"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [SVG_棚卸分析比較表].[作成日時]"
    xSql = xSql & " AND TMP.[AspitID] = [SVG_棚卸分析比較表].[AspitID]"
    xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸分析比較表].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸分析比較表].[店舗CD]"
    xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸分析比較表].[部門CD]"
    xSql = xSql & " AND TMP.[大分類CD] = [SVG_棚卸分析比較表].[大分類CD]"
    xSql = xSql & " AND TMP.[中分類CD] = [SVG_棚卸分析比較表].[中分類CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [SVG_棚卸分析比較表].[企業食材CD]"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afUpdateWk_Meisai4", xSql, xParameterList)
    
    'UPDATE実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        apintResult = SQL_NG
        Exit Function
    End If
    
    '----------------------------------------------
    ' "ＸＸＸ_出力用"項目の更新
    '----------------------------------------------
    xParameterList.Clear
    xSql = ""
    If apintTaxIncludedDisplay = 2 Then
        xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET"
        xSql = xSql & " [前回単価_出力用] = TMP.前回単価"
        xSql = xSql & ",[今回単価_出力用] = TMP.今回単価"
        xSql = xSql & ",[前回棚卸金額_出力用] = TMP.前回棚卸金額"
        xSql = xSql & ",[今回棚卸金額_出力用] = TMP.今回棚卸金額"
        xSql = xSql & ",[対象期間入荷金額_出力用] = TMP.対象期間入荷金額"
        xSql = xSql & ",[実際使用金額_出力用] = TMP.対象期間入荷金額 + TMP.前回棚卸金額 - TMP.今回棚卸金額"
        xSql = xSql & " FROM"
        xSql = xSql & "(SELECT"
        xSql = xSql & " WORK.[作成日時]"
        xSql = xSql & ",WORK.[AspitID]"
        xSql = xSql & ",WORK.[企業CD]"
        xSql = xSql & ",WORK.[店舗CD]"
        xSql = xSql & ",WORK.[部門CD]"
        xSql = xSql & ",WORK.[大分類CD]"
        xSql = xSql & ",WORK.[中分類CD]"
        xSql = xSql & ",WORK.[企業食材CD]"
        xSql = xSql & ",CASE WHEN (CASE WHEN [前回棚卸日] >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
        xSql = xSql & " THEN dbo.fn_金額計算_小数端数処理(([前回単価] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN [前回棚卸日] >= ? THEN ? ELSE ? END) ELSE (CASE WHEN [前回棚卸日] >= ? THEN ? ELSE ? END) END)), 3, [消費税端数処理区分])"
        xSql = xSql & " ELSE [前回単価]"
        xSql = xSql & " END AS 前回単価"
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewStandardTaxRate)           '新消費税率
        Call xParameterList.AddMoney(apcurOldStandardTaxRate)           '旧消費税率
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewReducedTaxRate)            '新軽減税率
        Call xParameterList.AddMoney(apcurOldReducedTaxRate)            '旧軽減税率
        xSql = xSql & ",CASE WHEN (CASE WHEN [今回棚卸日] >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
        xSql = xSql & " THEN dbo.fn_金額計算_小数端数処理(([今回単価] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN [今回棚卸日] >= ? THEN ? ELSE ? END) ELSE (CASE WHEN [今回棚卸日] >= ? THEN ? ELSE ? END) END)), 3, [消費税端数処理区分])"
        xSql = xSql & " ELSE [今回単価]"
        xSql = xSql & " END AS 今回単価"
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewStandardTaxRate)           '新消費税率
        Call xParameterList.AddMoney(apcurOldStandardTaxRate)           '旧消費税率
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewReducedTaxRate)            '新軽減税率
        Call xParameterList.AddMoney(apcurOldReducedTaxRate)            '旧軽減税率
        xSql = xSql & ",CASE WHEN (CASE WHEN [前回棚卸日] >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
        xSql = xSql & " THEN ROUND(dbo.fn_金額計算_小数端数処理(([前回単価] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN [前回棚卸日] >= ? THEN ? ELSE ? END) ELSE (CASE WHEN [前回棚卸日] >= ? THEN ? ELSE ? END) END)), 3, [消費税端数処理区分]) * [前回棚卸数], 0)"
        xSql = xSql & " ELSE [前回棚卸金額]"
        xSql = xSql & " END AS 前回棚卸金額"
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewStandardTaxRate)           '新消費税率
        Call xParameterList.AddMoney(apcurOldStandardTaxRate)           '旧消費税率
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewReducedTaxRate)            '新軽減税率
        Call xParameterList.AddMoney(apcurOldReducedTaxRate)            '旧軽減税率
        xSql = xSql & ",CASE WHEN (CASE WHEN [今回棚卸日] >= [新消費税区分開始日] THEN [新消費税区分] ELSE [消費税区分] END) = 1"
        xSql = xSql & " THEN ROUND(dbo.fn_金額計算_小数端数処理(([今回単価] * 100) / (100 + (CASE WHEN [消費税率区分] = 1 THEN (CASE WHEN [今回棚卸日] >= ? THEN ? ELSE ? END) ELSE (CASE WHEN [今回棚卸日] >= ? THEN ? ELSE ? END) END)), 3, [消費税端数処理区分]) * [今回棚卸数], 0)"
        xSql = xSql & " ELSE [今回棚卸金額]"
        xSql = xSql & " END AS 今回棚卸金額"
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewStandardTaxRate)           '新消費税率
        Call xParameterList.AddMoney(apcurOldStandardTaxRate)           '旧消費税率
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewReducedTaxRate)            '新軽減税率
        Call xParameterList.AddMoney(apcurOldReducedTaxRate)            '旧軽減税率
        If apblnChkHaiki Then
            xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額_出力用, 0) + ISNULL(振替入庫.振替金額, 0) - ISNULL(振替出庫.振替金額, 0) - ISNULL(食材廃棄.廃棄金額,0) AS 対象期間入荷金額"
        ELSE
            xSql = xSql & ",ISNULL(仕入伝票.店舗仕入金額_出力用, 0) + ISNULL(振替入庫.振替金額, 0) - ISNULL(振替出庫.振替金額, 0) AS 対象期間入荷金額"
        End If
        xSql = xSql & " FROM [SVG_棚卸分析比較表] AS WORK"
        xSql = xSql & " LEFT JOIN [SVG_棚卸分析比較表2015_仕入] AS 仕入伝票 WITH(NOLOCK)"
        xSql = xSql & " ON 仕入伝票.[作成日時] = WORK.[作成日時]"
        xSql = xSql & " AND 仕入伝票.[AspitID] = WORK.[AspitID]"
        xSql = xSql & " AND 仕入伝票.[企業CD] = WORK.[企業CD]"
        xSql = xSql & " AND 仕入伝票.[店舗CD] = WORK.[店舗CD]"
        If apblnOutputBumon Then
            xSql = xSql & " AND 仕入伝票.[部門CD] = WORK.[部門CD]"
        End If
        xSql = xSql & " AND 仕入伝票.[企業食材CD] = WORK.[企業食材CD]"
        '振替入庫
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " G_振替F.企業CD"
        xSql = xSql & ",G_振替F.振替先店舗CD"
        If apblnOutputBumon Then
            xSql = xSql & ",G_振替F.振替先部門CD"
        End If
        xSql = xSql & ",G_振替F.企業食材CD"
        xSql = xSql & ",SUM(ISNULL("
        xSql = xSql & " CASE WHEN (CASE WHEN G_振替F.[振替日] >= [M_業者企業食材].[新消費税区分開始日] THEN [M_業者企業食材].[新消費税区分] ELSE [M_業者企業食材].[消費税区分] END) = 1"
        xSql = xSql & " THEN ROUND(dbo.fn_金額計算_小数端数処理((G_振替F.[振替単価] * 100) / (100 + (CASE WHEN [M_業者企業食材].[消費税率区分] = 1 THEN (CASE WHEN G_振替F.[振替日] >= ? THEN ? ELSE ? END) ELSE (CASE WHEN G_振替F.[振替日] >= ? THEN ? ELSE ? END) END)), 3, [M_企業仕入先].[消費税端数処理区分]) * G_振替F.[振替数量], 0)"
        xSql = xSql & " ELSE G_振替F.振替金額"
        xSql = xSql & " END,0)) AS 振替金額"
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewStandardTaxRate)           '新消費税率
        Call xParameterList.AddMoney(apcurOldStandardTaxRate)           '旧消費税率
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewReducedTaxRate)            '新軽減税率
        Call xParameterList.AddMoney(apcurOldReducedTaxRate)            '旧軽減税率
        xSql = xSql & " FROM G_振替F "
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
        xSql = xSql & " ON WK_食材単価.企業CD = G_振替F.[企業CD]"
        xSql = xSql & " AND WK_食材単価.店舗CD = G_振替F.[振替先店舗CD]"
        xSql = xSql & " AND WK_食材単価.企業食材CD = G_振替F.[企業食材CD]"
        xSql = xSql & " AND WK_食材単価.[開始日] <= G_振替F.[振替日]"
        xSql = xSql & " AND WK_食材単価.[終了日] > G_振替F.[振替日]"
        xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH (NOLOCK)"
        xSql = xSql & " ON [M_業者企業食材].[食材ID] = WK_食材単価.食材ID"
        xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業仕入先].[企業CD] = G_振替F.[企業CD]"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
        If (apintKeihiKbn = 0) Then     '経費科目在庫計上区分＝0:(計上しない)
            xSql = xSql & " LEFT JOIN M_科目 WITH (NOLOCK) "
            xSql = xSql & " ON G_振替F.企業CD = M_科目.企業CD "
            xSql = xSql & " AND G_振替F.科目CD = M_科目.科目CD "
            xSql = xSql & " LEFT JOIN M_企業食材 WITH (NOLOCK) "
            xSql = xSql & " ON G_振替F.企業CD = M_企業食材.企業CD "
            xSql = xSql & " AND G_振替F.企業食材CD = M_企業食材.企業食材CD "
            xSql = xSql & " LEFT JOIN M_大分類 WITH (NOLOCK) "
            xSql = xSql & " ON G_振替F.企業CD = M_大分類.企業CD "
            xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
            xSql = xSql & " LEFT JOIN M_科目 AS MDK WITH (NOLOCK) "
            xSql = xSql & " ON M_大分類.企業CD = MDK.企業CD "
            xSql = xSql & " AND M_大分類.科目CD = MDK.科目CD "
        End If
        xSql = xSql & " WHERE G_振替F.振替日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(apstrKikanFr, 10)
        Call xParameterList.AddVarchar(apstrKikanTo, 10)
        If (apintKeihiKbn = 0) Then     '経費科目在庫計上区分＝0:(計上しない)
            xSql = xSql & " AND ISNULL(M_科目.経費区分, MDK.経費区分) <> 1"
        End If
        xSql = xSql & " AND NOT EXISTS (SELECT * FROM M_店舗 WHERE M_店舗.企業CD = G_振替F.企業CD AND M_店舗.店舗CD = G_振替F.振替先店舗CD AND M_店舗.店舗区分 = 2)"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " G_振替F.企業CD"
        xSql = xSql & ",G_振替F.振替先店舗CD"
        If apblnOutputBumon Then
            xSql = xSql & ",G_振替F.振替先部門CD"
        End If
        xSql = xSql & ",G_振替F.企業食材CD"
        xSql = xSql & ") AS 振替入庫"
        xSql = xSql & " ON 振替入庫.[企業CD] = WORK.[企業CD]"
        xSql = xSql & " AND 振替入庫.[振替先店舗CD] = WORK.[店舗CD]"
        If apblnOutputBumon Then
            xSql = xSql & " AND 振替入庫.[振替先部門CD] = WORK.[部門CD]"
        End If
        xSql = xSql & " AND 振替入庫.[企業食材CD] = WORK.[企業食材CD]"
        '振替出庫
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "(SELECT"
        xSql = xSql & " G_振替F.企業CD"
        xSql = xSql & ",G_振替F.振替元店舗CD"
        If apblnOutputBumon Then
            xSql = xSql & ",G_振替F.振替元部門CD"
        End If
        xSql = xSql & ",G_振替F.企業食材CD"
        xSql = xSql & ",SUM(ISNULL("
        xSql = xSql & " CASE WHEN (CASE WHEN G_振替F.[振替日] >= [M_業者企業食材].[新消費税区分開始日] THEN [M_業者企業食材].[新消費税区分] ELSE [M_業者企業食材].[消費税区分] END) = 1"
        xSql = xSql & " THEN ROUND(dbo.fn_金額計算_小数端数処理((G_振替F.[振替単価] * 100) / (100 + (CASE WHEN [M_業者企業食材].[消費税率区分] = 1 THEN (CASE WHEN G_振替F.[振替日] >= ? THEN ? ELSE ? END) ELSE (CASE WHEN G_振替F.[振替日] >= ? THEN ? ELSE ? END) END)), 3, [M_企業仕入先].[消費税端数処理区分]) * G_振替F.[振替数量], 0)"
        xSql = xSql & " ELSE G_振替F.振替金額"
        xSql = xSql & " END,0)) AS 振替金額"
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewStandardTaxRate)           '新消費税率
        Call xParameterList.AddMoney(apcurOldStandardTaxRate)           '旧消費税率
        Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
        Call xParameterList.AddMoney(apcurNewReducedTaxRate)            '新軽減税率
        Call xParameterList.AddMoney(apcurOldReducedTaxRate)            '旧軽減税率
        xSql = xSql & " FROM G_振替F "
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
        xSql = xSql & " ON WK_食材単価.企業CD = G_振替F.[企業CD]"
        xSql = xSql & " AND WK_食材単価.店舗CD = G_振替F.[振替元店舗CD]"
        xSql = xSql & " AND WK_食材単価.企業食材CD = G_振替F.[企業食材CD]"
        xSql = xSql & " AND WK_食材単価.[開始日] <= G_振替F.[振替日]"
        xSql = xSql & " AND WK_食材単価.[終了日] > G_振替F.[振替日]"
        xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH (NOLOCK)"
        xSql = xSql & " ON [M_業者企業食材].[食材ID] = WK_食材単価.食材ID"
        xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業仕入先].[企業CD] = G_振替F.[企業CD]"
        xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
        If (apintKeihiKbn = 0) Then     '経費科目在庫計上区分＝0:(計上しない)
            xSql = xSql & " LEFT JOIN S_振替伝票HF WITH (NOLOCK)"
            xSql = xSql & " ON G_振替F.企業CD = S_振替伝票HF.企業CD"
            xSql = xSql & " AND G_振替F.振替伝票番号 = S_振替伝票HF.振替伝票番号"
            xSql = xSql & " LEFT JOIN M_企業食材 WITH (NOLOCK)"
            xSql = xSql & " ON G_振替F.企業CD = M_企業食材.企業CD"
            xSql = xSql & " AND G_振替F.企業食材CD = M_企業食材.企業食材CD"
            xSql = xSql & " LEFT JOIN M_大分類 WITH (NOLOCK)"
            xSql = xSql & " ON M_企業食材.企業CD = M_大分類.企業CD"
            xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD"
            xSql = xSql & " LEFT JOIN VM_食材分類別科目"
            xSql = xSql & " ON VM_食材分類別科目.企業CD = S_振替伝票HF.企業CD"
            xSql = xSql & " AND VM_食材分類別科目.店舗CD = S_振替伝票HF.振替元店舗CD"
            xSql = xSql & " AND VM_食材分類別科目.部門CD = S_振替伝票HF.振替元部門CD"
            xSql = xSql & " AND VM_食材分類別科目.大分類CD = M_企業食材.大分類CD"
            xSql = xSql & " AND VM_食材分類別科目.中分類CD = M_企業食材.中分類CD"
            xSql = xSql & " LEFT JOIN M_科目 WITH (NOLOCK)"
            xSql = xSql & " ON M_科目.企業CD = G_振替F.企業CD"
            xSql = xSql & " AND M_科目.科目CD = CASE WHEN IsNull(S_振替伝票HF.振替元科目CD,G_振替F.科目CD) <> 0"
            xSql = xSql & " THEN IsNull(S_振替伝票HF.振替元科目CD,G_振替F.科目CD) ELSE IsNull(VM_食材分類別科目.科目CD,M_大分類.科目CD) END"
        End If
        xSql = xSql & " WHERE G_振替F.振替日 BETWEEN ? AND ? "
        Call xParameterList.AddVarchar(apstrKikanFr, 10)
        Call xParameterList.AddVarchar(apstrKikanTo, 10)
        If (apintKeihiKbn = 0) Then     '経費科目在庫計上区分＝0:(計上しない)
            xSql = xSql & " AND M_科目.経費区分 <> 1 "
        End If
        xSql = xSql & " AND NOT EXISTS (SELECT * FROM M_店舗 WHERE M_店舗.企業CD = G_振替F.企業CD AND M_店舗.店舗CD = G_振替F.振替元店舗CD AND M_店舗.店舗区分 = 2)"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " G_振替F.企業CD"
        xSql = xSql & ",G_振替F.振替元店舗CD"
        If apblnOutputBumon Then
            xSql = xSql & ",G_振替F.振替元部門CD"
        End If
        xSql = xSql & ",G_振替F.企業食材CD"
        xSql = xSql & ") AS 振替出庫 "
        xSql = xSql & " ON 振替出庫.[企業CD] = WORK.[企業CD]"
        xSql = xSql & " AND 振替出庫.[振替元店舗CD] = WORK.[店舗CD]"
        If apblnOutputBumon Then
            xSql = xSql & " AND 振替出庫.[振替元部門CD] = WORK.[部門CD]"
        End If
        xSql = xSql & " AND 振替出庫.[企業食材CD] = WORK.[企業食材CD]"
        If apblnChkHaiki Then   '入出庫数量から廃棄数量を差し引く
            '食材廃棄
            xSql = xSql & " LEFT JOIN "
            xSql = xSql & "(SELECT"
            xSql = xSql & " [G_食材廃棄F].企業CD"
            xSql = xSql & ",[G_食材廃棄F].店舗CD"
            If apblnOutputBumon Then
                xSql = xSql & ",[G_食材廃棄F].部門CD"
            End If
            xSql = xSql & ",[G_食材廃棄F].企業食材CD"
            xSql = xSql & ",SUM(ISNULL("
            xSql = xSql & " CASE WHEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= [M_業者企業食材].[新消費税区分開始日] THEN [M_業者企業食材].[新消費税区分] ELSE [M_業者企業食材].[消費税区分] END) = 1"
            xSql = xSql & " THEN ROUND(dbo.fn_金額計算_小数端数処理(([G_食材廃棄F].[廃棄単価] * 100) / (100 + (CASE WHEN [M_業者企業食材].[消費税率区分] = 1 THEN (CASE WHEN [G_食材廃棄F].[廃棄日] >= ? THEN ? ELSE ? END) ELSE (CASE WHEN [G_食材廃棄F].[廃棄日] >= ? THEN ? ELSE ? END) END)), 3, [M_企業仕入先].[消費税端数処理区分]) * [G_食材廃棄F].[廃棄数量], 0)"
            xSql = xSql & " ELSE [G_食材廃棄F].廃棄金額"
            xSql = xSql & " END,0)) AS 廃棄金額"
            Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
            Call xParameterList.AddMoney(apcurNewStandardTaxRate)           '新消費税率
            Call xParameterList.AddMoney(apcurOldStandardTaxRate)           '旧消費税率
            Call xParameterList.AddVarchar(apstrNewTaxRateStartDate, 10)    '新消費税開始日
            Call xParameterList.AddMoney(apcurNewReducedTaxRate)            '新軽減税率
            Call xParameterList.AddMoney(apcurOldReducedTaxRate)            '旧軽減税率
            xSql = xSql & " FROM [G_食材廃棄F] WITH (NOLOCK) "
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
            xSql = xSql & " ON WK_食材単価.企業CD = [G_食材廃棄F].[企業CD]"
            xSql = xSql & " AND WK_食材単価.店舗CD = [G_食材廃棄F].[店舗CD]"
            xSql = xSql & " AND WK_食材単価.企業食材CD = [G_食材廃棄F].[企業食材CD]"
            xSql = xSql & " AND WK_食材単価.[開始日] <= [G_食材廃棄F].[廃棄日]"
            xSql = xSql & " AND WK_食材単価.[終了日] > [G_食材廃棄F].[廃棄日]"
            xSql = xSql & " LEFT JOIN [M_業者企業食材] WITH (NOLOCK)"
            xSql = xSql & " ON [M_業者企業食材].[食材ID] = WK_食材単価.食材ID"
            xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK)"
            xSql = xSql & " ON [M_企業仕入先].[企業CD] = [G_食材廃棄F].[企業CD]"
            xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_業者企業食材].[業者CD]"
            xSql = xSql & " WHERE 廃棄日 BETWEEN ? AND ? "
            Call xParameterList.AddVarchar(apstrKikanFr, 10)
            Call xParameterList.AddVarchar(apstrKikanTo, 10)
            xSql = xSql & " GROUP BY"
            xSql = xSql & " [G_食材廃棄F].企業CD"
            xSql = xSql & ",[G_食材廃棄F].店舗CD"
            If apblnOutputBumon Then
                xSql = xSql & ",[G_食材廃棄F].部門CD"
            End If
            xSql = xSql & ",[G_食材廃棄F].企業食材CD"
            xSql = xSql & ") AS 食材廃棄 "
            xSql = xSql & " ON 食材廃棄.[企業CD] = WORK.[企業CD]"
            xSql = xSql & " AND 食材廃棄.[店舗CD] = WORK.[店舗CD]"
            If apblnOutputBumon Then
                xSql = xSql & " AND 食材廃棄.[部門CD] = WORK.[部門CD]"
            End If
            xSql = xSql & " AND 食材廃棄.[企業食材CD] = WORK.[企業食材CD]"
        End If
        xSql = xSql & " WHERE WORK.[作成日時] = ?"
        xSql = xSql & " AND WORK.[AspitID] = ?"
        xSql = xSql & " AND WORK.[大分類計フラグ] = 0"
        xSql = xSql & " AND WORK.[中分類計フラグ] = 0"
        xSql = xSql & " AND WORK.[合計フラグ] = 0"
        Call xParameterList.AddVarchar(apstrSysDate, 19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
        xSql = xSql & ") AS TMP"
        xSql = xSql & " WHERE TMP.[作成日時] = [SVG_棚卸分析比較表].[作成日時]"
        xSql = xSql & " AND TMP.[AspitID] = [SVG_棚卸分析比較表].[AspitID]"
        xSql = xSql & " AND TMP.[企業CD] = [SVG_棚卸分析比較表].[企業CD]"
        xSql = xSql & " AND TMP.[店舗CD] = [SVG_棚卸分析比較表].[店舗CD]"
        xSql = xSql & " AND TMP.[部門CD] = [SVG_棚卸分析比較表].[部門CD]"
        xSql = xSql & " AND TMP.[大分類CD] = [SVG_棚卸分析比較表].[大分類CD]"
        xSql = xSql & " AND TMP.[中分類CD] = [SVG_棚卸分析比較表].[中分類CD]"
        xSql = xSql & " AND TMP.[企業食材CD] = [SVG_棚卸分析比較表].[企業食材CD]"
    Else
        xSql = xSql & "UPDATE [SVG_棚卸分析比較表] SET"
        xSql = xSql & " [前回単価_出力用] = 前回単価"
        xSql = xSql & ",[今回単価_出力用] = 今回単価"
        xSql = xSql & ",[前回棚卸金額_出力用] = 前回棚卸金額"
        xSql = xSql & ",[今回棚卸金額_出力用] = 今回棚卸金額"
        xSql = xSql & ",[対象期間入荷金額_出力用] = 対象期間入荷金額"
        xSql = xSql & ",[実際使用金額_出力用] = 実際使用金額"
        xSql = xSql & " WHERE [作成日時] = ?"
        xSql = xSql & " AND [AspitID] = ?"
        xSql = xSql & " AND [大分類計フラグ] = 0"
        xSql = xSql & " AND [中分類計フラグ] = 0"
        xSql = xSql & " AND [合計フラグ] = 0"
        Call xParameterList.AddVarchar(apstrSysDate, 19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    End If
    
    'UPDATE実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWk_Meisai(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        apintResult = SQL_NG
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afUpdateWk_Meisai = True
    
End Function


Function afCreateSQL_TheoreticalValue(ByVal vKonkaiFlg, ByVal vShimeNextYM, ByVal vTanaYM, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSQL_TheoreticalValue()
'*  機能概要    : 棚卸数の理論値を取得するSQLの作成
'*  引数        : ByVal vKonkaiFlg : 0:前回棚卸 1:今回棚卸(IN)
'*              : ByVal vShimeNextYM :締年月の翌月(IN)
'*              : ByVal vTanaYM :棚卸日の年月(IN)
'*              : ByRef rParameterList :パラメータリスト(OUT)
'*  戻り値      : SQL文
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql
    
    xSql = ""
    If vKonkaiFlg = 0 Then
        xSql = xSql & "  ROUND(ISNULL(TMP_前回棚卸.棚卸数 ,"
    Else
        xSql = xSql & "  ROUND(ISNULL(TMP_今回棚卸.棚卸数 ,"
    End If
    '【締済み】
    xSql = xSql & "        CASE WHEN ? < ?"
    Call rParameterList.AddVarchar(vTanaYM, 7)      '棚卸日の年月
    Call rParameterList.AddVarchar(vShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
    If vKonkaiFlg = 0 Then
        xSql = xSql & "       THEN IsNull(在庫履歴_前回.当月末棚卸数,0)"
    Else
        xSql = xSql & "       THEN IsNull(在庫履歴_今回.当月末棚卸数,0)"
    End If
    '【当月】
    xSql = xSql & "         WHEN ? = ?"
    Call rParameterList.AddVarchar(vTanaYM, 7)      '棚卸日の年月
    Call rParameterList.AddVarchar(vShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])
    xSql = xSql & "       THEN IsNull(GZ_数量.当月末理論在庫数,0)"
    '【翌月以降】
    xSql = xSql & "       ELSE IsNull(GZ_数量.翌月末理論在庫数,0)"
    xSql = xSql & "       END"
    xSql = xSql & "  ),3)"    

    afCreateSQL_TheoreticalValue = xSql

End Function

Function afCreateSQL_HanseihinMasterTanka(ByVal vTableName, ByVal vTanaDate, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSQL_HanseihinMasterTanka()
'*  機能概要    : 半製品のマスタ単価を取得するSQLの作成
'*  引数        : ByVal vTableName : 参照テーブル名(IN)([TEMP_今回棚卸日マスタ単価] or [TEMP_前回棚卸日マスタ単価])
'*              : ByVal vTanaDate : 棚卸日(IN)
'*              : ByRef rParameterList :パラメータリスト(OUT)
'*  戻り値      : SQL文
'*  備考        : 引数で取得元のテーブル名を指定して使用する
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql
    
    xSql = ""
    xSql = xSql & " CASE WHEN " & vTableName & ".配送部門CD = 0"
    '===配送部門設定なしのﾊﾟﾀｰﾝ===
    '　→半製品原価 or 新半製品原価
    xSql = xSql & "      THEN CASE WHEN " & vTableName & ".新半製品開始日 > ? THEN " & vTableName & ".半製品原価 ELSE " & vTableName & ".新半製品原価 END"
    Call rParameterList.AddVarchar(vTanaDate, 10)    '棚卸日
    '===配送部門設定ありのﾊﾟﾀｰﾝ===
    '　→(半製品原価 or 新半製品原価)＋【振替単価の考慮】
    xSql = xSql & "                ELSE CASE WHEN " & vTableName & ".新半製品開始日 > ?"
    Call rParameterList.AddVarchar(vTanaDate, 10)    '棚卸日
    '--*半製品原価使用時*--
    xSql = xSql & "                          THEN"
    xSql = xSql & "                               CASE WHEN " & vTableName & ".新振替単価開始日 > ?"
    Call rParameterList.AddVarchar(vTanaDate, 10)    '棚卸日
    '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：半製品原価 * (1 + 振替単価 * 0.01)
    '                  ：振替単価適用区分 = 1(UP金額)   ：半製品原価 + 振替単価
    '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                                    THEN CASE " & vTableName & ".振替単価適用区分"
    xSql = xSql & "                                             WHEN 0 THEN " & vTableName & ".半製品原価 * (1 + " & vTableName & ".振替単価 * 0.01)"
    xSql = xSql & "                                             WHEN 1 THEN " & vTableName & ".半製品原価 + " & vTableName & ".振替単価"
    xSql = xSql & "                                             WHEN 2 THEN " & vTableName & ".振替単価"
    xSql = xSql & "                                         END"
    '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：半製品原価 * (1 + 新振替単価 * 0.01)
    '                    ：新振替単価適用区分 = 1(UP金額)   ：半製品原価 + 新振替単価
    '                    ：新振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                                    ELSE CASE " & vTableName & ".新振替単価適用区分"
    xSql = xSql & "                                             WHEN 0 THEN " & vTableName & ".半製品原価 * (1 + " & vTableName & ".新振替単価 * 0.01)"
    xSql = xSql & "                                             WHEN 1 THEN " & vTableName & ".半製品原価 + " & vTableName & ".新振替単価"
    xSql = xSql & "                                             WHEN 2 THEN " & vTableName & ".新振替単価"
    xSql = xSql & "                                         END"
    xSql = xSql & "                                    END"
    xSql = xSql & "                          ELSE"
    '--*新半製品原価使用時*--
    xSql = xSql & "                              CASE WHEN " & vTableName & ".新振替単価開始日 > ?"
    Call rParameterList.AddVarchar(vTanaDate, 10)    '棚卸日
    '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：新半製品原価 * (1 + 振替単価 * 0.01)
    '                  ：振替単価適用区分 = 1(UP金額)   ：新半製品原価 + 振替単価
    '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                                    THEN CASE " & vTableName & ".振替単価適用区分"
    xSql = xSql & "                                             WHEN 0 THEN " & vTableName & ".新半製品原価 * (1 + " & vTableName & ".振替単価 * 0.01)"
    xSql = xSql & "                                             WHEN 1 THEN " & vTableName & ".新半製品原価 + " & vTableName & ".振替単価"
    xSql = xSql & "                                             WHEN 2 THEN " & vTableName & ".振替単価"
    xSql = xSql & "                                         END"
    '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：新半製品原価 * (1 + 新振替単価 * 0.01)
    '                    ：新振替単価適用区分 = 1(UP金額)   ：新半製品原価 + 新振替単価
    '                    ：新振替単価適用区分 = 2(固定金額) ：新振替単価
    xSql = xSql & "                                    ELSE CASE " & vTableName & ".新振替単価適用区分"
    xSql = xSql & "                                             WHEN 0 THEN " & vTableName & ".新半製品原価 * (1 + " & vTableName & ".新振替単価 * 0.01)"
    xSql = xSql & "                                             WHEN 1 THEN " & vTableName & ".新半製品原価 + " & vTableName & ".新振替単価"
    xSql = xSql & "                                             WHEN 2 THEN " & vTableName & ".新振替単価"
    xSql = xSql & "                                         END"
    xSql = xSql & "                                    END"
    xSql = xSql & "                          END"
    xSql = xSql & "                END"
    
    afCreateSQL_HanseihinMasterTanka = xSql

End Function

Function afCreateSQL_ShokuzaiMasterTanka(ByVal vTableName, ByVal vTanaDate, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSQL_ShokuzaiMasterTanka()
'*  機能概要    : 食材のマスタ単価を取得するSQLの作成
'*  引数        : ByVal vTableName : 参照テーブル名(IN)([TEMP_今回棚卸日マスタ単価] or [TEMP_前回棚卸日マスタ単価])
'*              : ByVal vTanaDate : 棚卸日(IN)
'*              : ByRef rParameterList :パラメータリスト(OUT)
'*  戻り値      : SQL文
'*  備考        : 引数で取得元のテーブル名を指定して使用する
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql
    
    xSql = ""
    xSql = xSql & " CASE WHEN " & vTableName & ".配送部門CD = 0"
    '===配送部門設定なしのﾊﾟﾀｰﾝ===
    '　→店舗売価（店舗単価適用区分、新単価開始日は考慮済）
    xSql = xSql & "      THEN " & vTableName & ".店舗売価"
    xSql = xSql & "      ELSE "
    '===配送部門設定ありのﾊﾟﾀｰﾝ===
    '　→店舗売価 ＋【振替単価の考慮】
    xSql = xSql & "            CASE WHEN " & vTableName & ".新振替単価開始日 > ?"
    Call rParameterList.AddVarchar(vTanaDate, 10)    '棚卸日
    '----振替単価使用時：振替単価適用区分 = 0(UP率)     ：店舗売価 * (1 + 振替単価 * 0.01)
    '                  ：振替単価適用区分 = 1(UP金額)   ：店舗売価 + 振替単価
    '                  ：振替単価適用区分 = 2(固定金額) ：振替単価
    xSql = xSql & "                 THEN CASE " & vTableName & ".振替単価適用区分"
    xSql = xSql & "                          WHEN 0 THEN " & vTableName & ".店舗売価 * (1 + " & vTableName & ".振替単価 * 0.01)"
    xSql = xSql & "                          WHEN 1 THEN " & vTableName & ".店舗売価 + " & vTableName & ".振替単価"
    xSql = xSql & "                          WHEN 2 THEN " & vTableName & ".振替単価"
    xSql = xSql & "                      END"
    '----新振替単価使用時：新振替単価適用区分 = 0(UP率)     ：店舗売価 * (1 + 新振替単価 * 0.01)
    '                    ：新振替単価適用区分 = 1(UP金額)   ：店舗売価 + 新振替単価
    '                    ：新振替単価適用区分 = 2(固定金額) ：新振替単価
    xSql = xSql & "                 ELSE CASE " & vTableName & ".新振替単価適用区分"
    xSql = xSql & "                          WHEN 0 THEN " & vTableName & ".店舗売価 * (1 + " & vTableName & ".新振替単価 * 0.01)"
    xSql = xSql & "                          WHEN 1 THEN " & vTableName & ".店舗売価 + " & vTableName & ".新振替単価"
    xSql = xSql & "                          WHEN 2 THEN " & vTableName & ".新振替単価"
    xSql = xSql & "                      END"
    xSql = xSql & "                 END"
    xSql = xSql & "      END"

    afCreateSQL_ShokuzaiMasterTanka = xSql

End Function

Function afCreateSQL_GetBaseTableTanka(ByVal vColumnName, ByVal vTanaYM, ByVal vShimeNextYM, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function afCreateSQL_GetBaseTableTanka()
'*  機能概要    : BASE_TABLEから単価を取得するSQLの作成
'*  引数        : ByVal vTableName : 参照テーブル項目(IN)([今回単価] or [前回単価])
'*              : ByVal vTanaYM :棚卸日の年月(IN)
'*              : ByVal vShimeNextYM :締年月の翌月(IN)
'*              : ByRef rParameterList :パラメータリスト(OUT)
'*  戻り値      : SQL文
'*  備考        : 単価の計算結果が0の場合は[G_棚卸].[棚卸単価]を表示する(締前の場合のみ)
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql
    
    xSql = ""
    xSql = xSql & " CASE WHEN ? < ?"    
    xSql = xSql & "      THEN BASE_TABLE." & vColumnName
    xSql = xSql & "      ELSE CASE WHEN BASE_TABLE." & vColumnName & " = 0 THEN BASE_TABLE." & vColumnName & "_棚卸F"
    xSql = xSql & "                ELSE BASE_TABLE." & vColumnName
    xSql = xSql & "                END"
    xSql = xSql & "      END"
    Call rParameterList.AddVarchar(vTanaYM, 7)      '棚卸日の年月
    Call rParameterList.AddVarchar(vShimeNextYM, 7) '締年月の翌月([G_在庫F].[年月])

    afCreateSQL_GetBaseTableTanka = xSql

End Function

Function afMakeWk_Chubunrui()
'************************************************************************
'*  関数名      : Function afMakeWk_Chubunrui()
'*  機能概要    : 中分類計データ作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Chubunrui")
    afMakeWk_Chubunrui = afMakeWk_Total(True, False, False)
End Function

Function afMakeWk_Daibunrui()
'************************************************************************
'*  関数名      : Function afMakeWk_Daibunrui()
'*  機能概要    : 大分類計データ作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Daibunrui")
    afMakeWk_Daibunrui = afMakeWk_Total(False, True, False)
End Function


Function afMakeWk_Gokei()
'************************************************************************
'*  関数名      : Function afMakeWk_Gokei()
'*  機能概要    : 合計データ作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Gokei")
    afMakeWk_Gokei = afMakeWk_Total(False, False, True)
End Function

Function afMakeWk_Total(ByVal vblnChuBunruiKei, ByVal vblnDaiBunruiKei, ByVal vblnGokei)
'************************************************************************
'*  関数名      : Function afMakeWk_Total()
'*  機能概要    : 中分類計データ・大分類計データ・合計データ作成
'*  引数        : ByVal vblnChuBunruiKei : 中分類計フラグ
'*              : ByVal vblnDaiBunruiKei : 大分類計フラグ
'*              : ByVal vblnGokei        : 合計フラグ
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 17.4.18 回転数の桁数処理修正 by 末永 
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xRcdCount
    
    afMakeWk_Total = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total1")
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "INSERT INTO SVG_棚卸分析比較表 "
    xSql = xSql & "(作成日時"
    xSql = xSql & ",AspitID"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    xSql = xSql & ",対象期間"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",部門CD"
    xSql = xSql & ",部門名称"
    xSql = xSql & ",前回棚卸日"
    xSql = xSql & ",今回棚卸日"
    xSql = xSql & ",在庫締表示"
    xSql = xSql & ",改ページキー"
    xSql = xSql & ",大分類CD"
    xSql = xSql & ",大分類名称"
    xSql = xSql & ",中分類CD"
    xSql = xSql & ",中分類名称"
    xSql = xSql & ",企業食材CD"
    xSql = xSql & ",企業食材名称"
    xSql = xSql & ",前回棚卸金額"
    xSql = xSql & ",対象期間入荷金額"
    xSql = xSql & ",今回棚卸金額"
    xSql = xSql & ",実際使用金額"
    xSql = xSql & ",回転数"
    xSql = xSql & ",実績"
    xSql = xSql & ",中分類計フラグ"
    xSql = xSql & ",大分類計フラグ"
    xSql = xSql & ",合計フラグ"
    xSql = xSql & ",明細罫線フラグ"
    xSql = xSql & ",[前回棚卸金額_出力用]"
    xSql = xSql & ",[今回棚卸金額_出力用]"
    xSql = xSql & ",[対象期間入荷金額_出力用]"
    xSql = xSql & ",[実際使用金額_出力用]"
    xSql = xSql & ") "
    
    '○SELECT句
    xSql = xSql & "SELECT"
    xSql = xSql & " 作成日時 "
    xSql = xSql & ",AspitID"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    xSql = xSql & ",対象期間"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",部門CD"
    xSql = xSql & ",部門名称"
    xSql = xSql & ",前回棚卸日"
    xSql = xSql & ",今回棚卸日"
    xSql = xSql & ",在庫締表示"
    xSql = xSql & ",改ページキー"
    If vblnChuBunruiKei Or vblnDaiBunruiKei Then
        xSql = xSql & ",大分類CD"
        xSql = xSql & ",大分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total2")
    Else
        xSql = xSql & ",0 AS 大分類CD"
        xSql = xSql & ",'' AS 大分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total3")
    End If
    If vblnChuBunruiKei Then
        xSql = xSql & ",中分類CD"
        xSql = xSql & ",中分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total4")
    Else
        xSql = xSql & ",0 AS 中分類CD"
        xSql = xSql & ",'' AS 中分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total5")
    End If
    xSql = xSql & ",'' AS 企業食材CD"
    xSql = xSql & ",'' AS 企業食材名称"
    xSql = xSql & ",SUM(前回棚卸金額) AS 前回棚卸金額"
    xSql = xSql & ",SUM(対象期間入荷金額) AS 対象期間入荷金額"
    xSql = xSql & ",SUM(今回棚卸金額) AS 今回棚卸金額"
    xSql = xSql & ",SUM(実際使用金額) AS 実際使用金額"
    xSql = xSql & ",CASE WHEN SUM(今回棚卸金額) = 0"
    xSql = xSql & " THEN 0"
    xSql = xSql & " ELSE ROUND(SUM(実際使用金額) / SUM(今回棚卸金額) ,1)"
    xSql = xSql & " END AS 回転数"
    If Not(apblnOutputMeisai) Then    '食材明細出力が無効
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total6")
        If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
            '理論値で表示→帳票表示時に理論値で計算した食材の有無を判断するためのﾌﾗｸﾞを立てる
            xSql = xSql & ",CASE WHEN SUM(CASE WHEN 前回棚卸未入力 = 0 AND 今回棚卸未入力 = 0 THEN 0 ELSE 1 END) = 0"
            xSql = xSql & " THEN 0"
            xSql = xSql & " ELSE 1"
            xSql = xSql & " END AS 実績"
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total7")
        Else
            '未入力として表示
            xSql = xSql & ",0 AS 実績"
            Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total8")
        End If
    Else
        xSql = xSql & ",'' AS 実績"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total9")
    End If
    If vblnChuBunruiKei Then
        xSql = xSql & ",1 AS 中分類計フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total10")
    Else
        xSql = xSql & ",0 AS 中分類計フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total11")
    End If
    If vblnDaiBunruiKei Then
        xSql = xSql & ",1 AS 大分類計フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total12")
    Else
        xSql = xSql & ",0 AS 大分類計フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total13")
    End If
    If vblnGokei Then
        xSql = xSql & ",1 AS 合計フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total14")
    Else
        xSql = xSql & ",0 AS 合計フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total15")
    End If
    If vblnDaiBunruiKei Then
        xSql = xSql & ",1 AS 明細罫線フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total16")
    Else
        xSql = xSql & ",0 AS 明細罫線フラグ"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total17")
    End If
    xSql = xSql & ",SUM([前回棚卸金額_出力用]) AS 前回棚卸金額_出力用"
    xSql = xSql & ",SUM([今回棚卸金額_出力用]) AS 今回棚卸金額_出力用"
    xSql = xSql & ",SUM([対象期間入荷金額_出力用]) AS 対象期間入荷金額_出力用"
    xSql = xSql & ",SUM([実際使用金額_出力用]) AS 実際使用金額_出力用"
    
    '○FROM句
    xSql = xSql & " FROM SVG_棚卸分析比較表 WITH (NOLOCK)"
    
    '○WHERE句
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    xSql = xSql & " AND 中分類計フラグ = 0"
    xSql = xSql & " AND 大分類計フラグ = 0"
    xSql = xSql & " AND 合計フラグ = 0"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    
    '○GROUP BY句
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 作成日時 "
    xSql = xSql & ",AspitID"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",企業CDL"
    xSql = xSql & ",企業名称L"
    xSql = xSql & ",企業名称R"
    xSql = xSql & ",対象期間"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",部門CD"
    xSql = xSql & ",前回棚卸日"
    xSql = xSql & ",今回棚卸日"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",部門名称"
    xSql = xSql & ",在庫締表示"
    xSql = xSql & ",改ページキー"
    If vblnChuBunruiKei Or vblnDaiBunruiKei Then
        xSql = xSql & ",大分類CD"
        xSql = xSql & ",大分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total18")
    End If
    If vblnChuBunruiKei Then
        xSql = xSql & ",中分類CD"
        xSql = xSql & ",中分類名称"
        Call csMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total19")
    End If
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afMakeWk_Total", xSql, xParameterList)
    
    'INSERT実行
    If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "afMakeWk_Total(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)) Then
        'DBアクセスエラー
        Set xParameterList = Nothing
        apintResult = SQL_NG
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afMakeWk_Total = True
    
End Function


Function afGetTenpoData()
'************************************************************************
'*  関数名      : Function afGetTenpoData()
'*  機能概要    : 明細の店舗セレクトボックス内容を取得する
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql
Dim xResult
Dim xParameterList
    
    afGetTenpoData = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetTenpoData")
    
    'SQL作成
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & ",企業CD"
    xSql = xSql & ",RIGHT('00000000' + CAST(企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(店舗CD AS VARCHAR), 4) AS VAL"
    xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 企業CD"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",店舗名称"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " CASE WHEN 企業CD = ? THEN 0 ELSE 企業CD END"
    xSql = xSql & ",店舗CD"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, apintTenpoCnt, apstrSelTenpoData, "afGetTenpoData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case SQL_NG
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        If apstrSelectTenpoCd = "" Then
            '初回起動時の場合、検索対象の店舗CDを設定
            apstrSelectTenpoCd = cfTryCStr(apstrSelTenpoData(3, 0))
        End If
        afGetTenpoData = True
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetBumonData()
'************************************************************************
'*  関数名      : Function afGetBumonData()
'*  機能概要    : 明細の部門セレクトボックス内容を取得する
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql
Dim xResult
Dim xParameterList
    
    afGetBumonData = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetBumonData")
    
    'SQL作成
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 部門CD"
    xSql = xSql & ",ISNULL(部門名称,'未設定') AS 部門名称"
    xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)) = ?"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    Call xParameterList.AddVarchar(apstrSelectTenpoCd, 12)
    xSql = xSql & " GROUP BY 部門CD,部門名称"
    xSql = xSql & " ORDER BY 部門CD"
    
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, apintBumonCnt, apstrSelBumonData, "afGetBumonData(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case SQL_NG
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        If apstrSelectBumonCd = "" Then
            '初回起動時の場合、検索対象の部門CDを設定
            apstrSelectBumonCd = cfTryCStr(apstrSelBumonData(0, 0))
        End If
        afGetBumonData = True
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetKigyoNm(xKigyoCd)
'************************************************************************
'*  関数名      : Function afGetKigyoNm()
'*  機能概要    : 企業名取得(ｼﾞｰ・ｻﾞｰのみ)
'*  引数        : xKigyoCd:企業コード
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xSql
Dim xParameterList
    
    '初期化
    afGetKigyoNm = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetKigyoNm")
    
    If (xKigyoCd = "99999999") Then
        apstrDispKigyoNm = ""
        afGetKigyoNm = True
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = ? "
    Call xParameterList.AddNumeric(xKigyoCd, 8, 0)
    
    apintResult = cfGetSearchData_Param(xSql, xParameterList, apstrDispKigyoNm, "afGetKigyoNm(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case SQL_NG
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        afGetKigyoNm = True
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList()
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : afCreateSQLから分離
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xstrDirection   '表示順(ASC or DESC)
    
    afGetWorkDataList = False
    
    Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList1")
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 大分類CD"
    xSql = xSql & ",大分類名称"
    xSql = xSql & ",中分類CD"
    xSql = xSql & ",中分類名称"
    xSql = xSql & ",企業食材CD"
    xSql = xSql & ",企業食材名称"
    xSql = xSql & ",単位名称"
    xSql = xSql & ",前回単価_出力用"
    xSql = xSql & ",今回単価_出力用"
    xSql = xSql & ",前回棚卸数"
    xSql = xSql & ",前回棚卸金額_出力用"
    xSql = xSql & ",対象期間入荷"
    xSql = xSql & ",対象期間入荷金額_出力用"
    xSql = xSql & ",今回棚卸数"
    xSql = xSql & ",今回棚卸金額_出力用"
    xSql = xSql & ",実際使用量"
    xSql = xSql & ",実際使用金額_出力用"
    xSql = xSql & ",回転数"
    xSql = xSql & ",実績"
    xSql = xSql & ",中分類計フラグ"
    xSql = xSql & ",大分類計フラグ"
    xSql = xSql & ",合計フラグ"
    xSql = xSql & ",対象期間"
    xSql = xSql & ",前回棚卸日"
    xSql = xSql & ",今回棚卸日"
    xSql = xSql & ",在庫締表示"
    xSql = xSql & ",前回棚卸未入力"
    xSql = xSql & ",今回棚卸未入力"
    xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    Call xParameterList.AddVarchar(apstrSysDate, 19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)
    If apintAddJyoken = 1 Then
        xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)) = ?"
        Call xParameterList.AddVarchar(apstrSelectTenpoCd, 12)
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList2")
        If apblnOutputBumon Then        '部門計を出力
            xSql = xSql & " AND 部門CD = ?"
            Call xParameterList.AddNumeric(apstrSelectBumonCd, 4, 0)
            Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList3")
        End If
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " CASE WHEN 企業CD = ? THEN 0 ELSE 企業CD END"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",部門CD"
    xSql = xSql & ",CASE 大分類CD WHEN 0 THEN 1 ELSE 0 END"
    xSql = xSql & ",大分類CD"
    xSql = xSql & ",CASE 中分類CD WHEN 0 THEN 1 ELSE 0 END"
    xSql = xSql & ",中分類CD"
    xSql = xSql & ",CASE 企業食材CD WHEN '' THEN 1 ELSE 0 END"
    xSql = xSql & ",大分類計フラグ"
    xSql = xSql & ",中分類計フラグ"
    '表示順(0:食材コード, 1:使用量(金額), 2:回転数, 3:今回棚卸金額, 4:今回単価)
    xstrDirection = cfIIf(apintDirection = P_CON_DIRECTION_ASC, "ASC", "DESC")
    Select Case apintRdoOrder
    Case P_CON_ORDER_SHOKUZAI_CODE
        xSql = xSql & ",企業食材CD " & xstrDirection
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList4")
    Case P_CON_ORDER_USE_KINGAKU
        xSql = xSql & ",実際使用金額_出力用 " & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList5")
    Case P_CON_ORDER_KAITENSU
        xSql = xSql & ",回転数 "  & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList6")
    Case P_CON_ORDER_TANAOROSHI_KINGAKU
        xSql = xSql & ",今回棚卸金額_出力用 "  & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList7")
    Case P_CON_ORDER_TANAOROSHI_TANKA
        xSql = xSql & ",今回単価_出力用 "  & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList8")
    End Select
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afGetWorkDataList", xSql, xParameterList)
    
    apintResult = cfMkArraySearchData_Param(xSql, xParameterList, aplngMeisaiCnt, apstrMeisaiData, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintResult
    Case SQL_NG
    Case SQL_DATA_NONE
    Case Else
        'SQL_SUCCESS
        apstrTaishoKikan        = apstrMeisaiData(P_CON_COL_TAISHOKIKAN,0)      '対象期間
        apstrZenTanaDate    = apstrMeisaiData(P_CON_COL_ZENKAI_TANAOROSHIBI,0)  '前回棚卸日
        apstrKonTanaDate    = apstrMeisaiData(P_CON_COL_KONKAI_TANAOROSHIBI,0)  '今回棚卸日
        afGetWorkDataList = True
    End Select
    Set xParameterList = Nothing
    
End Function


Function afCreateReportSql()
'************************************************************************
'*  関数名      : Function afCreateReportSql()
'*  機能概要    : 帳票出力用SQLの作成
'*  引数        : 無し
'*  戻り値      : 帳票出力用SQL
'*  備考        : 旧afCreateSQL
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xstrDirection   '表示順(ASC or DESC)
    
    Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql1")
    
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " *"
    xSql = xSql & " ," & apintNotInputDisplay & " AS 未入力表示方法"
    
    xSql = xSql & " FROM SVG_棚卸分析比較表 WITH(NOLOCK)"
    xSql = xSql & " WHERE 作成日時 = '" & apstrSysDate & "'"
    xSql = xSql & " AND AspitID = '" & SESSION("AspitID") & "'"
    If apintAddJyoken = 1 Then
        xSql = xSql & " AND CONVERT(NUMERIC,RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4)) = '" & apstrSelectTenpoCd & "'"
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql2")
        If apblnOutputBumon Then        '部門計を出力
            xSql = xSql & " AND 部門CD = " & apstrSelectBumonCd
            Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql3")
        End If
    End If
    If Not(apblnOutputMeisai) Then    '食材明細出力が無効
        xSql = xSql & " AND ([大分類計フラグ] = 1 OR [中分類計フラグ] = 1 OR [合計フラグ] = 1)"
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql4")
    End If
    xSql = xSql & " ORDER BY"
    xSql = xSql & " CASE WHEN 企業CD = " & aplngLogonKigyoCd & " THEN 0 ELSE 企業CD END"
    xSql = xSql & ",店舗CD"
    xSql = xSql & ",部門CD"
    xSql = xSql & ",CASE 大分類CD WHEN 0 THEN 1 ELSE 0 END"
    xSql = xSql & ",大分類CD"
    xSql = xSql & ",CASE 中分類CD WHEN 0 THEN 1 ELSE 0 END"
    xSql = xSql & ",中分類CD"
    xSql = xSql & ",CASE 企業食材CD WHEN '' THEN 1 ELSE 0 END"
    xSql = xSql & ",大分類計フラグ"
    xSql = xSql & ",中分類計フラグ"
    '表示順(0:食材コード, 1:使用量(金額), 2:回転数, 3:今回棚卸金額, 4:今回単価)
    xstrDirection = cfIIf(apintDirection = P_CON_DIRECTION_ASC, "ASC", "DESC")
    Select Case apintRdoOrder
    Case P_CON_ORDER_SHOKUZAI_CODE
        xSql = xSql & ",企業食材CD " & xstrDirection
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql5")
    Case P_CON_ORDER_USE_KINGAKU
        xSql = xSql & ",実際使用金額_出力用 " & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql6")
    Case P_CON_ORDER_KAITENSU
        xSql = xSql & ",回転数 "  & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql7")
    Case P_CON_ORDER_TANAOROSHI_KINGAKU
        xSql = xSql & ",今回棚卸金額_出力用 "  & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql8")
    Case P_CON_ORDER_TANAOROSHI_TANKA
        xSql = xSql & ",今回単価_出力用 "  & xstrDirection
        xSql = xSql & ",企業食材CD"
        Call csMonitorLog("meisai_ajax_search.asp", "afCreateReportSql9")
    End Select
    
    afCreateReportSql = xSql
    
    Call csSQLMonitorLog("meisai_ajax_search.asp", "afCreateReportSql", xSql, Nothing)
    
End Function

Sub asCreateReportPdf()
'************************************************************************
'*  関数名      : Sub asCreateReportPdf()
'*  機能概要    : 帳票出力処理
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim objSvfAccessor
    Dim iWhichRpt
    Dim xstrNotInputDescription '未入力食材表示方法の説明
    
    Call csMonitorLog("meisai_ajax_search.asp", "asCreateReportPdf")
    
    If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then
        xstrNotInputDescription = "理：理論値込で表示"
    Else
        xstrNotInputDescription = "未：棚卸未入力"
    End If
    
On Error Resume Next
    '帳票エンジンのオブジェクト生成
    Set objSvfAccessor = New SvfAccessor
    
    If apblnOutputMeisai Then
        objSvfAccessor.pLayoutFileName = "tgr470.xml"
    Else
        objSvfAccessor.pLayoutFileName = "tgr470_1.xml"
    End If
    
    'データ抽出SQL
    objSvfAccessor.pSql = apstrSql
    
    '出力形式(ページ,日付,時間)
    objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    
    '項目追加
    objSvfAccessor.AddItemAssign "出力明細", afPrintMeisaiText()
    If apblnOutputMeisai Then
        '食材明細出力時
        objSvfAccessor.AddItemAssign "表示順", afSortNameText()
        objSvfAccessor.AddItemAssign "未入力表示説明", xstrNotInputDescription
        objSvfAccessor.AddItemAssign "単価注意書き", cfIIf(apblnOutputBumon, "　", P_CON_TANKA_ATTENTION_MESSAGE)
    Else
        '食材明細を出力しない時
        objSvfAccessor.AddItemAssign "注意メッセージ", P_CON_ATTENTION_MESSAGE
    End If
    objSvfAccessor.AddItemAssign "部門出力", cfIIf(apblnOutputBumon, 1, 0)
    
    '帳票出力処理実行
    apstrPdfName = objSvfAccessor.Execute()
    bRunSuccess = (apstrPdfName <> "")
    iWhichRpt = CInt(Request.QueryString("cboReport"))
    
    If err <> 0 Then
        Call csOutputLogTxt(Err.Number, "asCreateReportPdf(meisai_ajax_search.asp):" & Err.Description & "【SQL】" & apstrSql, "Error", apstrLogName)
    End If
    
    'オブジェクトの破棄
    Set objSvfAccessor = Nothing
    
End Sub




'******
'*----- 返却データ作成処理用サブルーチン
'******

Sub asCreateHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Kensaku()
'*  機能概要    : 明細HTML作成(検索条件表示部)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'************************************************************************
Dim xVisibilityButtonPrev       '「前のデータ」ボタンのvisibility値
Dim xVisibilityButtonNext       '「次のデータ」ボタンのvisibility値
Dim xDisplayButtonTable         'ボタン表示領域テーブルのdisplay値

Dim xVisibilityPdfButtonAll     'PDF出力ボタンのvisibility値
Dim xVisibilityPdfButtonSelect  'PDF出力ボタンのvisibility値
Dim xVisibilityPdfButtonTenpo   'PDF出力ボタンのvisibility値
Dim xDisplayPdfButtonTable      'PDF出力ボタン表示領域テーブルのdisplay値

Dim xSelectIdx
Dim xVal
Dim xIdx
    
    '次へ/前へボタン表示制御
    xVisibilityButtonPrev = "hidden"
    xVisibilityButtonNext = "hidden"
    xDisplayButtonTable   = "none"
    If apintTenpoKbn = 1 Then
        '店舗セレクトボックスの現在選択されているデータ位置を取得
        For xIdx = 0 To apintTenpoCnt - 1
            xVal = cfTryCStr(apstrSelTenpoData(3, xIdx))
            If xVal = apstrSelectTenpoCd Then 
                xSelectIdx = xIdx
            End If
        Next
        '現在の選択位置が0よりも大きい場合は、「前へ」を表示
        If 0 < xSelectIdx Then
            xVisibilityButtonPrev = "visible"
        End If 
        '現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
        If xSelectIdx < apintTenpoCnt - 1 Then
            xVisibilityButtonNext = "visible"
        End If
        'いずれかのボタンが表示されている場合はボタン領域を表示
        If xVisibilityButtonPrev = "visible" or xVisibilityButtonNext = "visible" Then
            xDisplayButtonTable = "block"
        End If
    End If
    
    'PDF出力ボタン表示制御
    xVisibilityPdfButtonAll    = "hidden"
    xVisibilityPdfButtonSelect = "hidden"
    xVisibilityPdfButtonTenpo  = "hidden"
    xDisplayPdfButtonTable     = "none"
    If apintTenpoKbn = 1 Then
        '本部ログイン時
        If apintTenpoCnt > 0 Then
            xVisibilityPdfButtonAll = "visible"
            If apintTenpoCnt > 1 Then
                xVisibilityPdfButtonSelect = "visible"
            End If
            xDisplayPdfButtonTable = "block"
        End If
    Else
        '店舗ログイン時
        xVisibilityPdfButtonTenpo = "visible"
        xDisplayPdfButtonTable    = "block"
    End If
%>

<form name="frmMeisai">
<!-- 検索条件部作成 -->

<!-- ページ遷移用hidden -->
<input type="hidden" name="hidSelPos" value="<% = xSelectIdx%>">
  

<div id="divMeisai_jouken" style="width:<% = P_CON_MEISAI_TABLE_WIDTH %>; padding-top: 10px">
    <!-- 前へ / 次へ ボタン -->
    <table style="display:<% = xDisplayButtonTable%>">
    <tr>
        <td>
            <img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
             onclick="asjBtnMovePage('0');" style="visibility:<% = xVisibilityButtonPrev%>" />
        </td>  
        <td>
            <img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right" id="btnNextData" alt="次のデータ"
             onclick="asjBtnMovePage('1');" style="visibility:<% = xVisibilityButtonNext%>" />
        </td>
    </tr>
    </table>
    <!-- 検索条件表示部 -->
    <div class="divKensakuFrame">
        <table class="tbl_link">
        <tr>
            <td style="width:70px;">対象期間</td>
            <td style="width:5px;">：</td>
            <td style="width:400px;"><% = apstrTaishoKikan %></td>
            <td style="width:65px;">出力条件</td>
            <td style="width:5px;">：</td>
            <td><% = afOutputJyokenText() %></td>
        </tr>
        <%
        If apintTenpoKbn = 1 Then
            Select Case apintFcMode
            Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
                'ＦＣジー・ＦＣザー…（企業名／出力明細）（店舗名）（表示順）
        %>
        <tr>
            <td><% = cfIIf(Left(apstrSelectTenpoCd, 8) = "99999999", "企業名", cfIIf(apintFcMode = G_CON_FC_MODE_SEE, "企業名(R)", "企業名(E)")) %></td>
            <td>：</td>
            <td><% = apstrDispKigyoNm%></td>
            <td>出力明細</td>
            <td>：</td>
            <td><% = afOutputMeisaiText() %></td>
        </tr>
        <tr>
            <td>店舗名</td>
            <td>：</td>
            <td>
                <select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
                    <% Call csMakeTblList(apstrSelTenpoData, apintTenpoCnt, 3, 1, apstrSelectTenpoCd) %>
                </select>
            </td>
        </tr>
        <%
            Case G_CON_FC_MODE_NORMAL, G_CON_FC_MODE_SVR
                '通常ログイン・SVRログイン…（店舗名／出力明細）（表示順）
        %>
        <tr>
            <td>店舗名</td>
            <td>：</td>
            <td>
                <select id="selTenpo_meisai" name="selTenpoMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiTenpoChange(this.value)">
                    <% Call csMakeTblList(apstrSelTenpoData, apintTenpoCnt, 3, 1, apstrSelectTenpoCd) %>
                </select>
            </td>
            <td>出力明細</td>
            <td>：</td>
            <td><% = afOutputMeisaiText() %></td>
        </tr>
        <%
            End Select
            If apblnOutputMeisai Then
        %>
        <tr>
            <td>表示順</td>
            <td>：</td>
            <td><% = afSortNameText() %></td>
        </tr>
        <%
            End If
        Else
            '店舗ログイン時…（表示順／出力明細）
        %>
        <tr>
            <td><% = cfIIf(apblnOutputMeisai, "表示順", "&nbsp;") %></td>
            <td><% = cfIIf(apblnOutputMeisai, "：", "&nbsp;") %></td>
            <td><% = cfIIf(apblnOutputMeisai, afSortNameText(), "&nbsp;") %></td>
            <td>出力明細</td>
            <td>：</td>
            <td><% = afOutputMeisaiText() %></td>
        </tr>
        <input type="hidden" id="selTenpo_meisai" name="selTenpoMeisai" value="<% = Right("00000000" & aplngLogonKigyoCd, 8) & Right("0000" & aplngTenpoCd, 4)%>">
        <%
        End If
        %>
        </table>
    </div>
</div>
    <!-- PDF出力ﾎﾞﾀﾝ表示 -->
    <br>
    <table style="display:<% = xDisplayPdfButtonTable %>">
        <tr>
            <%If apintTenpoKbn = 1 Then %>
            <%'本部ログイン時 %>
            <!-- 全データ出力 -->
            <td width="100px" >
                <img src="<% = G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全店舗PDF出力"
                 style="margin-right:10px; visibility:<% = xVisibilityPdfButtonAll%>;" onclick="asjOutPDFAllOnClick();" />
            </td>
            <!-- 選択データ出力 -->
            <td width="100px">
                <img src="<% = G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
                 style="visibility:<% = xVisibilityPdfButtonSelect%>;" onclick="asjOutPDFOnClick(<% = cfIIf(apblnOutputBumon, 1, 0)%>);" />
            </td>
            <%Else %>
            <%'店舗ログイン時 %>
            <!-- データ出力 -->
            <td width="100px">
                <img src="<% = G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="店舗PDF出力"
                 style="visibility:<% = xVisibilityPdfButtonTenpo%>;" onclick="asjOutPDFOnClick(<% = cfIIf(apblnOutputBumon, 1, 0)%>);" />
            </td>
            <%End If %>
        </tr>
    </table>
    <br>
    <!-- 部門セレクト -->
    <table style="width:<% = P_CON_MEISAI_TABLE_WIDTH %>;">
    <tr>
        <td width="540px" class="cell_left cell_bottom">
            <% If apblnOutputBumon Then %>
            <span style="margin-right:5px">部門名</span>
            <span style="margin-right:5px">：</span>
            <select id="selBumon_meisai" name="selBumonMeisai" class="sel_MeisaiTenpo" onchange="asjSelMeisaiBumonChange(this.value)">
                <% Call csMakeTblList(apstrSelBumonData, apintBumonCnt, 0, 1, apstrSelectBumonCd) %>
            </select>
            <% End If %>
        </td>
        <td width="*" class="cell_right cell_bottom">
            <div class="divZaikoShimeText"><% = apstrMeisaiData(P_CON_COL_ZAIKO_SHIME,0) %></div>
            <%If apblnOutputMeisai Then%>
                ？：使用量マイナス
                <br>
                <%If apintNotInputDisplay = P_CON_DISPLAY_THEORETICAL_VALUE Then %>
                理：理論値込で表示
                <%Else %>
                未：棚卸未入力
                <%End If %>
            <%End If %>
        </td>
    </tr>
    </table>

    <!-- 引継用隠し項目 -->
    <input type="hidden" name="hidWkCreateDate" value="<% = apstrSysDate%>">
    <input type="hidden" name="hidselTenpo" value="<% = apstrSelTenpo%>">
    <input type="hidden" id="hidrdoNotInputDisplay" value="<% = apintNotInputDisplay %>">
    <input type="hidden" id="hidOutputBumon" value="<% = cfIIf(apblnOutputBumon, 1, 0) %>">
    <input type="hidden" id="hidOutputDaiBunrui" value="<% = cfIIf(apblnOutputDaiBunrui, 1, 0) %>">
    <input type="hidden" id="hidOutputChuBunrui" value="<% = cfIIf(apblnOutputChuBunrui, 1, 0) %>">
    <input type="hidden" id="hidOutputMeisai" value="<% = cfIIf(apblnOutputMeisai, 1, 0) %>">
    <input type="hidden" id="hidRdoOrder" value="<% = apintRdoOrder %>">
    <input type="hidden" id="hidRdoDirection" value="<% = apintDirection %>">

    <input type="hidden" name="hidselMeisaiTenpo">
    <input type="hidden" name="hidselMeisaiBumon">

</form>
<%
End sub


Sub asCreateHtml_Table()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Table()
'*  機能概要    : 明細表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xHeaderFlgDaiBunrui
Dim xHeaderFlgChuBunrui
Dim xCellClass
Dim xblnChuBunruiKei
Dim xblnDaiBunruiKei
Dim xblnGokei
Dim xblnShowAttentionFlg    '注意書き表示ﾌﾗｸﾞ
Dim xstrMessage             '注意書きメッセージ
Dim xIdx
    xHeaderFlgDaiBunrui = apblnOutputDaiBunrui
    xHeaderFlgChuBunrui = apblnOutputChuBunrui
    xCellClass = ""
    xblnShowAttentionFlg = False
    If Not apblnOutputMeisai Then   
        '食材明細出力が無効
        xstrMessage = P_CON_ATTENTION_MESSAGE
    Else
        '食材明細出力が有効
        xstrMessage = P_CON_TANKA_ATTENTION_MESSAGE
        If Not apblnOutputBumon Then
            '部門計を表示しない場合⇒単価についてのメッセージを表示
            xblnShowAttentionFlg = True
        End If
    End If
    
%>
<!-- 明細部作成 -->
<div id="divMeisaiFrame" style="height:auto;">

<table class="tbl_radius tbl_shadow " style="width:<% = P_CON_MEISAI_TABLE_WIDTH %>;">
<%
    'テーブルヘッダ出力
    Call asCreateHtml_Header()
    
    For xIdx = 0 To UBound(apstrMeisaiData, 2)
        xblnChuBunruiKei = CBool(apstrMeisaiData(P_CON_COL_CHUBUNRUI_FLG,xIdx))
        xblnDaiBunruiKei = CBool(apstrMeisaiData(P_CON_COL_DAIBUNRUI_FLG,xIdx))
        xblnGokei = CBool(apstrMeisaiData(P_CON_COL_GOKEI_FLG,xIdx))
        If Not apblnOutputMeisai Then   '食材明細出力が無効
            If CStr(apstrMeisaiData(P_CON_COL_JISSEKI,xIdx)) = "1" Then
                '理論値で計算した明細がある場合⇒理論値を加味することを示すメッセージを表示
                xblnShowAttentionFlg = True
            End If
        Else    '食材明細出力が有効
            If apblnOutputDaiBunrui Then    '大分類計出力が有効
                If xHeaderFlgDaiBunrui And Not(xblnChuBunruiKei) And Not(xblnDaiBunruiKei) And Not(xblnGokei) Then
                    '大分類計の後、明細行ならば直前に大分類ヘッダ出力
                    xHeaderFlgDaiBunrui = False
                    Call asCreateHtml_BunruiHeader("大分類名：" & apstrMeisaiData(P_CON_COL_DAIBUNRUI_CD,xIdx) & " " & apstrMeisaiData(P_CON_COL_DAIBUNRUI_NM,xIdx))
                End If
            End If
            If apblnOutputChuBunrui Then    '中分類計出力が有効
                If xHeaderFlgChuBunrui And Not(xblnChuBunruiKei) And Not(xblnDaiBunruiKei) And Not(xblnGokei) Then
                    '中分類計の後、明細行ならば直前に中分類ヘッダ出力(中分類CD=0の場合は表示しない)
                    xHeaderFlgChuBunrui = False
                    If cfTryCInt(apstrMeisaiData(P_CON_COL_CHUBUNRUI_CD,xIdx),0) <> 0 Then
                        Call asCreateHtml_BunruiHeader("中分類名：" & apstrMeisaiData(P_CON_COL_CHUBUNRUI_CD,xIdx) & " " & apstrMeisaiData(P_CON_COL_CHUBUNRUI_NM,xIdx))
                    End If
                End If
            End If
            If Not(xblnChuBunruiKei) And Not(xblnDaiBunruiKei) And Not(xblnGokei) Then
                '明細行を出力
                xCellClass = afToggleCellClass(xCellClass)
                Call asCreateHtml_TableMeisai(xCellClass, xIdx)
            End If
        End If
        If apblnOutputChuBunrui Then    '中分類計出力が有効
            If xblnChuBunruiKei Then
                xHeaderFlgChuBunrui = True
                '中分類計の集計行を作成
                If apblnOutputMeisai Then
                    xCellClass = "cell_field_sum1"
                Else
                    xCellClass = afToggleCellClass(xCellClass)
                End If
                Call asCreateHtml_TableTotal(True, False, False, xCellClass, xIdx)
            End If
        End If
        If apblnOutputDaiBunrui Then    '大分類計出力が有効
            If xblnDaiBunruiKei Then
                xHeaderFlgDaiBunrui = True
                '大分類計の集計行を作成
                If apblnOutputMeisai Or apblnOutputChuBunrui Then
                    xCellClass = "cell_field_sum1"
                Else
                    xCellClass = afToggleCellClass(xCellClass)
                End If
                Call asCreateHtml_TableTotal(False, True, False, xCellClass, xIdx)
            End If
        End If
        If xblnGokei Then
            '合計行を作成
            xCellClass = "cell_field_sum2"
            Call asCreateHtml_TableTotal(False, False, True, xCellClass, xIdx)
        End If
    Next
%>
</table>
<%If xblnShowAttentionFlg Then %>
    <table style="width:<%=P_CON_MEISAI_TABLE_WIDTH%>;">
    <tr>
        <td class="cell_right"><%=xstrMessage %></td>
    </tr>
    </table>
<%End If %>
</div>
<%
End Sub

Sub asCreateHtml_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Header() 
'*  機能概要    : 明細表示(テーブルヘッダ行)のHTMLを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
<%'棚卸日の表示' %>
<tr >
<td colspan="5" class="cell_noborder"></td>
<td class="cell_center cell_noborder" style="background-color:transparent" colspan="2">
    (<% = apstrZenTanaDate %>)
</td>
<td colspan="2"></td>
<td class="cell_center cell_noborder" style="background-color:transparent" colspan="2">
    (<% = apstrKonTanaDate %>)
</td>
<td colspan="4" class="cell_noborder"></td>
</tr>
<tr>
    <td class="cell_header cell_center" rowspan="2" nowrap>
        <% = cfIIf(apblnOutputMeisai, "食材コード", "分類コード") %>
    </td>
    <td class="cell_header cell_center" rowspan="2" nowrap>
        <% = cfIIf(apblnOutputMeisai, "食材名称【規格】", "分類名称") %>
    </td>
    <td class="cell_header cell_center" rowspan="2" nowrap>
        単位
    </td>
    <td class="cell_header cell_center" rowspan="2" nowrap>
        前回評価単価
    </td>
    <td class="cell_header cell_center" rowspan="2" nowrap>
        今回評価単価
    </td>
    <td class="cell_header cell_center" colspan="2" nowrap>
        前回棚卸残
    </td>
    <td class="cell_header cell_center" colspan="2" nowrap>
        対象期間入荷
    </td>
    <td class="cell_header cell_center" colspan="2" nowrap>
        今回棚卸残
    </td>
    <td class="cell_header cell_center" colspan="2" nowrap>
        実際使用量
    </td>
    <td class="cell_header cell_center" rowspan="2" nowrap>
        回転数
    </td>
    <td class="cell_header cell_center" rowspan="2" nowrap>
        <!-- 実績 -->
        &nbsp;
    </td>
</tr>
<tr>
    <td class="cell_header cell_center" nowrap>
        数量
    </td>
    <td class="cell_header cell_center" nowrap>
        金額
    </td>
    <td class="cell_header cell_center" nowrap>
        数量
    </td>
    <td class="cell_header cell_center" nowrap>
        金額
    </td>
    <td class="cell_header cell_center" nowrap>
        数量
    </td>
    <td class="cell_header cell_center" nowrap>
        金額
    </td>
    <td class="cell_header cell_center" nowrap>
        数量
    </td>
    <td class="cell_header cell_center" nowrap>
        金額
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_BunruiHeader(ByVal vText)
'************************************************************************
'*  関数名      : Sub asCreateHtml_BunruiHeader() 
'*  機能概要    : 明細表示(大分類ヘッダ行・中分類ヘッダ行)のHTMLを出力する
'*  引数        : ByVal vText : ヘッダ行のテキスト
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
<tr>
    <td class="cell_field cell_field_sum1 cell_left" colspan="15"><% = vText %></td>
</tr>
<%
End Sub

Sub asCreateHtml_TableMeisai(ByVal vCellClass, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableMeisai()
'*  機能概要    : 明細表示(明細行)のHTMLを出力する
'*  引数        : ByVal vCellClass : セルのクラス
'*              : ByVal vIdx       : 行INDEX
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 17.4.18 回転数の桁数処理修正 by 末永 
'************************************************************************
Dim xZenTanaBlankFlg    '前回棚卸関連項目の空白表示フラグ
Dim xKonTanaBlankFlg    '今回棚卸関連項目の空白表示フラグ
    
    xZenTanaBlankFlg = False
    xKonTanaBlankFlg = False
    
    If apstrMeisaiData(P_CON_COL_ZENTANA_IS_BLANK,vIdx) And apintNotInputDisplay = P_CON_DISPLAY_NOT_INPUTTED Then
        '前回棚卸未入力 And 未入力食材を未入力として表示の場合
        xZenTanaBlankFlg = True
    End If
    
    If apstrMeisaiData(P_CON_COL_KONTANA_IS_BLANK,vIdx) And apintNotInputDisplay = P_CON_DISPLAY_NOT_INPUTTED Then
        '今回棚卸未入力 And 未入力食材を未入力として表示の場合
        xKonTanaBlankFlg = True
    End If
%>
<!-- 明細 -->
<tr>
    <!-- 企業食材CD -->
    <td class="<% = vCellClass %> cell_left" nowrap>
        <% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_SHOKUZAI_CD,vIdx)) %>
    </td>
    <!-- 企業食材名称 -->
    <td class="<% = vCellClass %> cell_left" nowrap>
        <% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_SHOKUZAI_NM,vIdx)) %>
    </td>
    <!-- 単位名称 -->
    <td class="<% = vCellClass %> cell_center" nowrap>
        <% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_TANI,vIdx)) %>
    </td>
    <!-- 前回評価単価 -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = afFormat_Tanka(apstrMeisaiData(P_CON_COL_ZENKAI_TANKA,vIdx)) %>
    </td>
    <!-- 今回評価単価 -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = afFormat_Tanka(apstrMeisaiData(P_CON_COL_KONKAI_TANKA,vIdx)) %>
    </td>
    <!-- 前回棚卸残（数量） -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = cfIIf(xZenTanaBlankFlg, "&nbsp;", afFormat_Suryo(apstrMeisaiData(P_CON_COL_ZENKAI_SURYO,vIdx))) %>
    </td>
    <!-- 前回棚卸残（金額） -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = cfIIf(xZenTanaBlankFlg, "&nbsp;", afFormat_Kingaku(apstrMeisaiData(P_CON_COL_ZENKAI_KINGAKU,vIdx))) %>
    </td>
    <!-- 対象期間入荷（数量） -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = afFormat_Suryo(apstrMeisaiData(P_CON_COL_TAISHO_SURYO,vIdx)) %>
    </td>
    <!-- 対象期間入荷（金額） -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = afFormat_Kingaku(apstrMeisaiData(P_CON_COL_TAISHO_KINGAKU,vIdx)) %>
    </td>
    <!-- 今回棚卸残（数量） -->
    <td class="<% = vCellClass %> cell_right"nowrap>
        <% = cfIIf(xKonTanaBlankFlg, "&nbsp;", afFormat_Suryo(apstrMeisaiData(P_CON_COL_KONKAI_SURYO,vIdx))) %>
    </td>
    <!-- 今回棚卸残（金額） -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = cfIIf(xKonTanaBlankFlg, "&nbsp;", afFormat_Kingaku(apstrMeisaiData(P_CON_COL_KONKAI_KINGAKU,vIdx))) %>
    </td>
    <!-- 実際使用量（数量） -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = afFormat_Suryo(apstrMeisaiData(P_CON_COL_JISSAI_SURYO,vIdx)) %>
    </td>
    <!-- 実際使用量（金額） -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = afFormat_Kingaku(apstrMeisaiData(P_CON_COL_KJISSAI_KINGAKU,vIdx)) %>
    </td>
    <!-- 回転数 -->
    <td class="<% = vCellClass %> cell_right" nowrap>
        <% = cfFormatCommaNumber(Round(apstrMeisaiData(P_CON_COL_KAITENSU,vIdx),1),1) %>
    </td>
    <!-- 実績 -->
    <td class="<% = vCellClass %> cell_center" nowrap>
        <% = cfHtmlEncode(apstrMeisaiData(P_CON_COL_JISSEKI,vIdx)) %>
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_TableTotal(ByVal vblnChuBunruiKei, ByVal vblnDaiBunruiKei, ByVal vblnGokei, ByVal vCellClass, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TableTotal() 
'*  機能概要    : 明細表示(集計行)のHTMLを出力する
'*  引数        : ByVal vblnChuBunruiKei : 中分類計フラグ
'*              : ByVal vblnDaiBunruiKei : 大分類計フラグ
'*              : ByVal vblnGokei        : 合計フラグ
'*              : ByVal vCellClass       : セルのクラス
'*              : ByVal vIdx             : 行INDEX
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xText
Dim xCode
Dim xName
    If vblnChuBunruiKei Then
        If apblnOutputMeisai Then
            xText = apstrMeisaiData(P_CON_COL_CHUBUNRUI_NM,vIdx) & "　計"
        Else
            xCode = apstrMeisaiData(P_CON_COL_CHUBUNRUI_CD,vIdx)
            xName = apstrMeisaiData(P_CON_COL_CHUBUNRUI_NM,vIdx)
        End If
    End If
    If vblnDaiBunruiKei Then
        If apblnOutputMeisai Then
            xText = apstrMeisaiData(P_CON_COL_DAIBUNRUI_NM,vIdx) & "　計"
        Else
            xCode = apstrMeisaiData(P_CON_COL_DAIBUNRUI_CD,vIdx)
            xName = apstrMeisaiData(P_CON_COL_DAIBUNRUI_NM,vIdx)
        End If
    End If
    If vblnGokei Then
        xText = "合計"
    End If
%>
<tr>
    <% If apblnOutputMeisai Or vblnGokei Then %>
    <td class="cell_field <% = vCellClass %> cell_left" colspan ="2">
        <% = xText %>
    </td>
    <% Else %>
    <td class="cell_field <% = vCellClass %> cell_left">
        <% = xCode %>
    </td>
    <td class="cell_field <% = vCellClass %> cell_left">
        <% = xName %>
    </td>
    <% End If %>
    <!-- 単位名称 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
    <!-- 前回評価単価 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
    <!-- 今回評価単価 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
    <!-- 前回棚卸数 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
    <!-- 前回棚卸金額 -->
    <td class="cell_field <% = vCellClass %> cell_right">
        <% = FormatNumber(apstrMeisaiData(P_CON_COL_ZENKAI_KINGAKU,vIdx),0,-1,0,-1) %>
    </td>
    <!-- 対象期間入荷 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
    <!-- 対象期間入荷金額 -->
    <td class="cell_field <% = vCellClass %> cell_right">
        <% = FormatNumber(apstrMeisaiData(P_CON_COL_TAISHO_KINGAKU,vIdx),0,-1,0,-1) %>
    </td>
    <!-- 今回棚卸数 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
    <!-- 今回棚卸金額 -->
    <td class="cell_field <% = vCellClass %> cell_right">
        <% = FormatNumber(apstrMeisaiData(P_CON_COL_KONKAI_KINGAKU,vIdx),0,-1,0,-1) %>
    </td>
    <!-- 実際使用量 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
    <!-- 実際使用金額 -->
    <td class="cell_field <% = vCellClass %> cell_right">
        <% = FormatNumber(apstrMeisaiData(P_CON_COL_KJISSAI_KINGAKU,vIdx),0,-1,0,-1) %>
    </td>
    <!-- 回転数 -->
    <td class="cell_field <% = vCellClass %> cell_right">
        <% = cfFormatCommaNumber(apstrMeisaiData(P_CON_COL_KAITENSU,vIdx),1) %>
    </td>
    <!-- 実績 -->
    <td class="cell_field <% = vCellClass %> cell_center">
        &nbsp;
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_Pdf()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pdf()
'*  機能概要    : 帳票出力HTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    
    '帳票表示HTMLの生成
    If bRunSuccess Then
        'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示
%>
<script language="javascript">
<!--
    var jOption
    jOption = ""
    jOption = jOption + "width = 900"
    jOption = jOption + ",height = 600"
    jOption = jOption + ",left = 50"
    jOption = jOption + ",top = 50"
    jOption = jOption + ",menubar = no"
    jOption = jOption + ",toolbar = no"
    jOption = jOption + ",location = no"
    jOption = jOption + ",status = no"
    jOption = jOption + ",resizable = yes"
    jOption = jOption + ",scrollbars = no"
    var xPdfWin = window.open("../tgr470/pop_pdf.asp?hidPdfName=<% = apstrPdfName %>", "", jOption)
//-->
</script>
<%
    Else
        '出力ｴﾗｰ
        Call SendRunReportError()
    End If
    
End Sub




'******
'*----- 名称変換等サブルーチン
'******

Function afOutputJyokenText()
'************************************************************************
'*  関数名      : Function afOutputJyokenText()
'*  機能概要    : 出力条件の名称を返却する
'*  引数        : 無し
'*  戻り値      : 出力条件の名称
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    If apblnChkHaiki Then
        afOutputJyokenText = "入出庫数量から廃棄数量を差し引く"
    Else
        afOutputJyokenText = "選択なし"
    End If
End Function

Function afOutputMeisaiText()
'************************************************************************
'*  関数名      : Function afOutputMeisaiText()
'*  機能概要    : 出力明細の名称を返却する
'*  引数        : 無し
'*  戻り値      : 出力明細の名称
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xOutputMeisaiText
Dim xTmp
    xTmp = ""
    xOutputMeisaiText = ""
    If apblnOutputBumon Then
        xOutputMeisaiText = xOutputMeisaiText & xTmp & "部門計"
        xTmp = "・"
    End If
    If apblnOutputDaiBunrui Then
        xOutputMeisaiText = xOutputMeisaiText & xTmp & "大分類計"
        xTmp = "・"
    End If
    If apblnOutputChuBunrui Then
        xOutputMeisaiText = xOutputMeisaiText & xTmp & "中分類計"
        xTmp = "・"
    End If
    If apblnOutputMeisai Then
        xOutputMeisaiText = xOutputMeisaiText & xTmp & "食材明細"
        xTmp = "・"
    End If
    afOutputMeisaiText = xOutputMeisaiText & "を出力"
End Function

Function afPrintMeisaiText()
'************************************************************************
'*  関数名      : Function afPrintMeisaiText()
'*  機能概要    : 出力明細の名称を返却する（帳票用）
'*  引数        : 無し
'*  戻り値      : 出力明細の名称
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
Dim xOutputMeisaiText
Dim xTmp
    xTmp = "（"
    xOutputMeisaiText = ""
    If apblnOutputDaiBunrui Then
        xOutputMeisaiText = xOutputMeisaiText & xTmp & "大分類計"
        xTmp = "・"
    End If
    If apblnOutputChuBunrui Then
        xOutputMeisaiText = xOutputMeisaiText & xTmp & "中分類計"
        xTmp = "・"
    End If
    If apblnOutputMeisai Then
        xOutputMeisaiText = xOutputMeisaiText & xTmp & "食材明細"
        xTmp = "・"
    End If
    
    If xOutputMeisaiText = "" Then
        '部門計のみ出力時は何も表示されないようにする
        afPrintMeisaiText = "　"
    Else
        afPrintMeisaiText = xOutputMeisaiText & "）"
    End If
    
End Function


Function afSortNameText()
'************************************************************************
'*  関数名      : Function afSortNameText()
'*  機能概要    : 表示順の名称を返却する
'*  引数        : 無し
'*  戻り値      : 表示順の名称
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    Dim xstrDirection
    
    xstrDirection = cfIIf(apintDirection = P_CON_DIRECTION_ASC, "(昇順)", "(降順)")
    
    Select Case apintRdoOrder
    Case P_CON_ORDER_SHOKUZAI_CODE
        afSortNameText = "食材コード" & xstrDirection
    Case P_CON_ORDER_USE_KINGAKU
        afSortNameText = "使用量(金額)" & xstrDirection
    Case P_CON_ORDER_KAITENSU
        afSortNameText = "回転数" & xstrDirection
    Case P_CON_ORDER_TANAOROSHI_KINGAKU
        afSortNameText = "今回棚卸金額" & xstrDirection
    Case P_CON_ORDER_TANAOROSHI_TANKA
        afSortNameText = "今回単価" & xstrDirection
    End Select
End Function


Function afFormat_Tanka(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Tanka()
'*  機能概要    : 単価をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み単価
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    afFormat_Tanka = FormatNumber(vValue, 2, -1, 0, -1)
End Function


Function afFormat_Suryo(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Suryo()
'*  機能概要    : 数量をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み数量
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    afFormat_Suryo = FormatNumber(vValue, 3, -1, 0, -1)
End Function


Function afFormat_Kingaku(ByVal vValue)
'************************************************************************
'*  関数名      : Function afFormat_Suryo()
'*  機能概要    : 金額をフォーマットして返却する
'*  引数        : ByVal vValue
'*  戻り値      : フォーマット済み金額
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    afFormat_Kingaku = FormatNumber(vValue, 0, -1, 0, -1)
End Function


Function afToggleCellClass(ByVal vCellClass)
'************************************************************************
'*  関数名      : Function afToggleCellClass()
'*  機能概要    : セルのクラスを返却する
'*  引数        : ByVal vCellClass : セルのクラス
'*  戻り値      : セルのクラス
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
    If vCellClass = "cell_field_odd" Then
        'INDEXが奇数な行：茶色
        afToggleCellClass = "cell_field"
    Else
        'INDEXが偶数な行：白
        afToggleCellClass = "cell_field_odd"
    End If
End Function
%>

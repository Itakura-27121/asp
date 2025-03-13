<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order_cpt.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf020/const.asp"-->
<!--#INCLUDE FILE="../thf020/common.asp"-->
<!--#INCLUDE FILE="../thf020/UserActionLog.asp"-->
<!--#INCLUDE FILE="../thf020/function_TuikaHatchu_vbs.asp"-->


<%
'************************************************************************
'*  ファイル名  : meisai_ajax.asp
'*  機能概要    : 明細部のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 14.8.29  商品情報表示レイヤーを利用 by 末永
'*              : Rev 14.10.16 発注実績項目更新処理のレスポンスアップ修正 by 田坂
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 14.12.17 IE8で100件表示後のページ遷移がエラーとなる現象を回避 by 田坂
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.2.24  締時間設定無しチェックを廃止 by 鈴木
'*              : Rev 15.4.17  SQLエラーバグ対応 by 福岡
'*              : Rev 15.5.21  No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.8   CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'*              : Rev 16.4.13  発注量テキストにスペースが入るとページ遷移時にエラーとなる不具合に対応 by 土井
'*              : Rev 16.5.13  発注量に「+」,「3 1」等を入力してページ遷移時するとエラーとなる不具合を修正 by 田坂
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.25 数値入力用InputNumber導入（スマートフォン追加） by 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェックを追加・「Request("strLogName")」→「apstrLogName」 by 吉村
'*              : Rev 17.8.10  No.17_043 全部門選択時におけるSQL処理速度改善 by 松尾
'*              : Rev 17.10.4  No.17_052 食材マスタの中間テーブル構築(s-768) by 鈴木
'*              : Rev 18.5.9  【保守対応】発注分類リスト取得失敗時の不具合修正（help-2335） by 末永
'*              : Rev 18.11.27 No.18_049 タイムアウト・内部エラー改善(s-894) by 鈴木
'*              : Rev 19.6.18  No.19_007 イートアンド新受発注対応 by 松尾
'*              : Rev 19.10.29 No.19_035 更新後メッセージ調整 by 小川
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.8.5   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.9.3   No.261 発注支援機能の強化（s-1122） by 鈴木
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*              : Rev 22.2.18  No.318 レスポンス改善対応（s-1144） by 西野
'*              : Rev 22.4.7   No.321 発注支援機能の強化（s-1149） by 川上
'*              : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'*              : Rev 23.3.31  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.8.8  【保守対応】V2A9-872 発注入力　タイムアウトエラー（help-9959） by 松尾
'*              : Rev 23.11.7  V2A9-450 レスポンス向上対応 第2フェーズ（s-1208） by 阿部
'*              : Rev 25.1.20   V2A9-1183 発注入力（発注支援）検索エラーレスポンス対応 (help-13160) by tamura
'*              : Rev 24.03.06 V2A9-1207 部門違い発注データの再発生 (help-13428) by 廣瀬
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
	'■変数宣言
	Dim apProcessingResult	                                    '処理結果(P_CON_AJAX_RESULT_～～が格納される)
	Dim apstrServerName                                         'ｻｰﾊﾞｰ名
	Dim apintTaxRate                                            '消費税率
    Dim objBASP
    Set objBASP = Server.CreateObject("BASP21")
    
    '【当ファイル内で格納するデータ用変数】
    Dim apstrCreateDateTime                                     'ワーク作成日時
    Dim aparrHatchuHyojiKomoku()                                '明細表示項目
    Dim aparrMeisaiData()                                       '明細データ
    Dim aparrMeisaiData_Zenbumon()                              '明細データ(全部門発注数量を格納)
    Dim apGokeiKingakuHyojinaiyo_MiShime                        '合計金額表示内容_未締    ：SUM(表示対象食材.金額) + 発注締済合計金額
    Dim apGokeiKingakuHyojinaiyo_HatchuShimeZumi                '合計金額表示内容_発注締済：発注締済合計金額
    Dim apGokeiKingakuHyojinaiyo_GassanKingaku                  '合計金額表示内容_合算金額：SUM(表示対象食材.金額)
    Dim apGokeiKingakuHyojinaiyo_MiShime_DisplayFlag            'M_発注ｺﾝﾄﾛｰﾙ.合計金額表示内容_未締_表示フラグ(True：表示、False：非表示)
    Dim apGokeiKingakuHyojinaiyo_HatchuShimeZumi_DisplayFlag    'M_発注ｺﾝﾄﾛｰﾙ.合計金額表示内容_発注締済_表示フラグ(True：表示、False：非表示)
    Dim apGokeiKingakuHyojinaiyo_GassanKingaku_DisplayFlag      'M_発注ｺﾝﾄﾛｰﾙ.合計金額表示内容_合算金額_表示フラグ(True：表示、False：非表示)
    Dim apShimeJikiKubun                                        'M_発注ｺﾝﾄﾛｰﾙ.発注入力ﾃﾞｰﾀの締時機(0:先付発注の入力ﾃﾞｰﾀは、納品日を考慮した締時間のタイミングで締める、1:納品日に関係無く、締時間のタイミングで締める)
    Dim apTekiyo_DisplayFlag                                    '摘要表示フラグ(True：表示、False：非表示)
    Dim apShokuNoAnshin_DisplayFlag                             '食の安心情報表示フラグ(True：表示、False：非表示)
    Dim apObSettei_DisplayFlag                                  'OB設定表示フラグ(True：表示、False：非表示)
    Dim apObSetteiKubun                                         'OB設定区分(0：非表示、1：追加、2：削除、3：設定)
    Dim apHatchuShimeZumiRyoHyojiFlag                           '発注締済量表示フラグ(True：表示、False：非表示)
    Dim apZenshuJissekiHyojiFlag                                '前週実績表示フラグ(True：表示、False：非表示)
    Dim apZenkaiHatchuBiHyojiFlag                               '前回発注日表示フラグ(True：表示、False：非表示)
    Dim apZenkaiHatchuRyoHyojiFlag                              '前回発注量表示フラグ(True：表示、False：非表示)
    Dim apHatchuCommentHyojiFlag                                '発注ｺﾒﾝﾄ表示フラグ(True：表示、False：非表示)
    Dim apIsExistInputData                                      '入力中データ有無フラグ(True：入力中データ有り、False：入力中データ無し)
    Dim apUpdateResultCount                                     '更新結果件数
    Dim apZenBumonTable()                                       '全部門配列(全部門モード用)
    Dim apintTuikaHatchuKubun                                   '即受追加発注区分(0:通常 1:即受追加)
    Dim apBumonCD                                               '部門CD
    Dim xBumonHacchuBunruiCheckFlg                              '部門-発注分類選択妥当チェックフラグ

    '発注支援機能を使用する際の変数
    Dim apintHatchuAmountPatternCD                              '発注点数量ﾊﾟﾀｰﾝCD
    Dim apstrHatchuAmountPatternName                            '発注点数量ﾊﾟﾀｰﾝ名称
    Dim apblnOverwriteFlag                                      '発注入力済量上書きﾌﾗｸﾞ
    Dim apintHatchuAmountPatternKubun                           '発注点数量パターン設定区分(0:設定無し 1:業態設定を使用 2:店舗設定を使用 )
    
    '【更新チェックエラー配列】エラー情報発生時に配列にする(宣言時は配列ではない)
    Dim apCheckShimeTimeOver_Error                              '締時間跨ぎチェックエラー配列
    Dim apCheckShimeZumi_Error                                  '締済みチェックエラー配列
    Dim apCheckUpdateAnotherUser_Error                          '他ユーザ更新チェックエラー配列
    Dim apUpdateHacchuF_Error                                   'H_発注Fへの登録更新処理エラー配列
    
    '【ページ遷移用】
    Dim apintMeisai_SqlResult       'SELECT実行結果
    Dim apintRcdCount               '検索結果レコード数
    Dim aplngRcdNumber              'レコード位置
    
    '【発注関連共通関数用】
    Dim apObjVbs_Order
    
    '【タブレット全部門判断】
	Dim apblnAllBumon_Tab
    
    Dim apRequestDataMap
    
    
    Call csMonitorLog("meisai_ajax.asp", "START")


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
    apstrLogName            = apRequestDataMap.GetStr("strLogName")
    Set apRequestDataMap = Nothing
    
    apBumonCD = Request("intBumonCD")

	apblnAllBumon_Tab = (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET And  Request("intZenBumonFlag") = 1)

    Set apObjVbs_Order = New vbs_order_cpt
    Call apObjVbs_Order.SetRequiredItem(apstrLogName,apblnConst_DebugMode)

	
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
    If Request("strShokuzaiMeisho") <> "" Then
        '食材名称をデコード
        Dim apTempShokuzaiMeisho
        apTempShokuzaiMeisho = cfRequestToCStrWithBASP("strShokuzaiMeisho", objBASP)
    End If
    
    '即受追加発注区分の取得
    apintTuikaHatchuKubun = cfRequestToCLng("intTuikaHatchuKubun", 0)
    
    '発注支援関連の引継ぎ値の取得
    apintHatchuAmountPatternCD = cfRequestToCLng("intHatchuAmountPatternCD", 0)
    apstrHatchuAmountPatternName = cfRequestToCStrWithBASP("strHatchuAmountPatternName", objBASP)
    apblnOverwriteFlag = CBool(Request("blnOverwriteFlag"))
    apintHatchuSupportCompositeKubun = cfRequestToCLng("intHatchuSupportCompositeKubun", 0)
    apintHatchuSupportCalculateKubun = cfRequestToCLng("intHatchuSupportCalculateKubun", 0)
    apintHatchuSupportFloorFlag = cfRequestToCLng("intHatchuSupportFloorFlag", 1)
    apintHatchuSupportYouhiKubun = cfRequestToCLng("intHatchuSupportYouhiKubun", 1)
    apintHacchuSupportUriageShukkoMishoriKamiKubun = cfRequestToCLng("intHacchuSupportUriageShukkoMishoriKamiKubun", 0)
    apstrTanaoroshiDate = cfRequestToCStr("strTanaoroshiDate")
    apstrUriageShukkoDate = cfRequestToCStr("strUriageShukkoDate")
    apintHatchuAmountPatternKubun = cfRequestToCLng("intHatchuAmountPatternKubun", P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_NONE) 
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
    Call asMain()
    
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
    If CLng(Request("intShoriMode")) = P_CON_SHORI_MODE_ORDERBOOK_DELETE Then
        'HIDDEN生成
        Response.Clear()
        Call asCreateHtml_IdxData()  
    Else
	    Select Case apProcessingResult
	    Case P_CON_AJAX_RESULT_SUCCESS	                    '処理成功
        Case Else   '各種エラー(javascript側でメッセージを表示)
	        Response.Clear()    'エラー時は定数のみを返す
            Response.Write(apProcessingResult)
	    End Select          
    End If

    Set apObjVbs_Order = Nothing
    Set objBASP = Nothing

	Call csMonitorLog("meisai_ajax.asp", "END")

'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.10.16 発注実績項目更新処理のレスポンスアップ修正 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェックを追加 by 吉村
'*              : Rev 18.5.9  【保守対応】発注分類リスト取得失敗時の不具合修正（help-2335） by 末永
'*              : Rev 24.03.06 V2A9-1207 部門違い発注データの再発生 (help-13428) by 廣瀬
'************************************************************************
Sub asMain()
    Dim xintShoriMode

	Call csMonitorLog("meisai_ajax.asp", "asMain")
    
    '--------------------------------------------------
    ' パラメータチェック
    '--------------------------------------------------
    xintShoriMode = CLng(Request("intShoriMode"))
    If xintShoriMode = P_CON_SHORI_MODE_SEARCH Or _
       xintShoriMode = P_CON_SHORI_MODE_SEARCH_ENTERD Or _
       xintShoriMode = P_CON_SHORI_MODE_PAGE_MOVE Or _
       xintShoriMode = P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD Then
        '・検索実行またはページ遷移時に『全部門フラグ（0:通常、1:全部門）が0で部門の指定値が存在しない（部門セレクト未生成状態？）』場合はＮＧ
        If Request("intZenBumonFlag") = 0 Then
            If Not IsNumeric(Request("intBumonCD")) Then
                Call asErrorLogForParameterShortness("asMain(meisai_ajax.asp)", "intBumonCD is wrong :" & Request("intBumonCD"), apstrLogName)
                apProcessingResult = P_CON_AJAX_RESULT_SEARCH_PARAMETER_SHORTNESS
                Exit Sub
            End If
        End If
    End If
    If xintShoriMode = P_CON_SHORI_MODE_UPDATE Then
        '・更新時に『作成日時が妥当な日時でない』場合はＮＧ
        If Not IsDate(Request("strCreateDateTime")) Then
            Call asErrorLogForParameterShortness("asMain(meisai_ajax.asp)", "strCreateDateTime wrong :" & Request("strCreateDateTime"), apstrLogName)
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_PARAMETER_SHORTNESS
            Exit Sub
        End If
    End If
    
    
    Select Case CLng(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH,P_CON_SHORI_MODE_SEARCH_ENTERD    '検索or発注入力済
        If CLng(Request("intShoriMode")) = P_CON_SHORI_MODE_SEARCH Then
            Call csCollectOperationLog("検索実行")
        Else
            Call csCollectOperationLog("発注入力済検索実行")
        End If

	    'アクションログ出力(検索開始)
        Call asPutUserActionLog_Search_Start(Request("intShoriMode") _
                                            ,Request("intMeisai_MaxCount") _
                                            ,Request("intBumonCD") _
                                            ,Request("intHatchuBunruiCD") _
                                            ,Request("lngShiiresakiCD") _
                                            ,Request("intHaisoPatternCD") _
                                            ,Request("intDaiBunruiCD") _
                                            ,Request("intChuBunruiCD") _
                                            ,Request("intShokuzaiCD_ShiteiKubun") _
                                            ,Request("strKigyoShokuzaiCD_From") _
                                            ,Request("strKigyoShokuzaiCD_To") _
                                            ,Request("strKigyoShokuzaiCD_Multi") _
                                            ,apTempShokuzaiMeisho _
                                            )

        '発注想定日チェック
        If Request("strHatchuSoteibi") < apObjVbs_Order.cfGetHatchuSoteibi() Then
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST
            Exit Sub
        End If        

'◆『Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409)』にて、既存実装を破棄、同様のチェックが実現できるように再実装する
'        '・部門毎に発注分類表示する設定時、検索条件で選択した部門-発注分類の設定が存在しない（発注分類セレクト連動失敗時）場合はＮＧ 
'        '※発注分類選択なし OR 発注分類未登録食材選択 OR 発注分類全登録食材選択の場合はチェックスルー
'        If CLng(Request("lngHacchuBunruiCtrl_Bumon")) = 1 And apBumonCD <> "0" And CLng(Request("intHatchuBunruiCD")) <> 0 and CLng(Request("intHatchuBunruiCD")) <> 99998 And CLng(Request("intHatchuBunruiCD")) <> 99999  Then
'            If Not afCheckBumonHacchuBunrui(xBumonHacchuBunruiCheckFlg) Then
'                Exit Sub
'            End If
'            If Not xBumonHacchuBunruiCheckFlg Then
'                Call asErrorLogForParameterShortness("asMain(meisai_ajax.asp)", "選択した部門-発注分類の設定が存在しません。部門CD:" & Request("intBumonCD") & "、発注分類CD:" & Request("intHatchuBunruiCD"), apstrLogName)
'                apProcessingResult = P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE
'                Exit Sub
'            End If
'        End If
        If cfRequestToCLng("intZenBumonFlag",0) = 0 Then
            If apBumonCD = "0" Then
                '店舗の部門存在判定検証処理
                If Not afValidateExistsBumon() Then
                    Exit Sub
                End If
            Else
                Dim xlngHacchuBunruiCD
                xlngHacchuBunruiCD = CLng(Request("intHatchuBunruiCD"))
                If xlngHacchuBunruiCD <> 0 And xlngHacchuBunruiCD <> 99998 And xlngHacchuBunruiCD <> 99999 Then
                    '部門CDと発注分類CDとの妥当性検証処理
                    If Not afValidateBumonHacchuBunrui() Then
                        Exit Sub
                    End If
                End If
            End If
        End If

        '作成日時をセット
        apstrCreateDateTime = cfSetDatetime()

        '操作監視履歴(検索開始)
        If Not cfSrchWriteLog(False,apstrCreateDateTime) Then
            Exit Sub
        End If


        '明細表示項目取得
        If Not afGetMeisaiHyojiKomoku() Then
            Exit Sub
        End If

        '明細部の表示前処理
        If Not afPrepareDisplayMeisai() Then
            Exit Sub
        End If

        'ワークデータ作成
        If Not afCreateWorkData() Then
            Exit Sub
        End If

        'ワークデータ取得
        If Not afGetWorkData() Then
            Exit Sub
        End If

        'HTML生成
        Call asCreateHtml_Meisai_Search()

	    'アクションログ出力(検索終了)
        Call asPutUserActionLog_Search_End(apintRcdCount)

        '操作監視履歴(検索終了)
        If Not cfSrchWriteEndLog(False,apstrCreateDateTime) Then
            Exit Sub
        End If

    Case P_CON_SHORI_MODE_PAGE_MOVE,P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD 'ページ遷移
        If Not afPageMove() Then
            Exit Sub
        End If
    Case P_CON_SHORI_MODE_UPDATE            '更新
        Call csCollectOperationLog("更新")
        If Not afUpdate() Then
            Exit Sub
        End If
    Case P_CON_SHORI_MODE_ORDERBOOK_DELETE  'オーダーブック削除
        If Not afDeleteFromOrderBook() Then
            Exit Sub
        End If
    Case P_CON_SHORI_MODE_TRANSITION_THF010 '発注条件設定へ遷移
        'アクションログ出力
        Call asPutUserActionLog_Transition("THF010",CBool(Request("blnUnUpdateDataExistsFlag")))
    Case P_CON_SHORI_MODE_TRANSITION_THF100 '発注状況一覧へ遷移
        'アクションログ出力
        Call asPutUserActionLog_Transition("THF100",CBool(Request("blnUnUpdateDataExistsFlag")))
    Case P_CON_SHORI_MODE_ORDERBOOK_SETTING 'オーダーブック設定
        'アクションログ出力
        Call asPutUserActionLog_Setting_OrderBook(Request("strShokuzaiCD"))
    End Select

    apProcessingResult = P_CON_AJAX_RESULT_SUCCESS
End Sub

Function afCheckBumonHacchuBunrui(ByRef rBumonHacchuBunruiCheckFlg)
'************************************************************************
'*  関数名      : afCheckBumonHacchuBunrui
'*  機能概要    : 部門-発注分類選択存在チェック
'*  引数        : rBumonHacchuBunruiCheckFlg:部門-発注分類選択チェックフラグ(True:チェックOK　False:チェックNG)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : Rev 25.3.10で破棄して、afValidateBumonHacchuBunrui()にて引継
'*  更新履歴    : Rev 18.5.9  【保守対応】発注分類リスト取得失敗時の不具合修正（help-2335） by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xIdx
    Dim xResultCode

    afCheckBumonHacchuBunrui = False

	Set xParameterList = New ParameterList

    xSql = xSql & "SELECT "
    xSql = xSql & "   企業CD "
    xSql = xSql & " FROM M_部門発注分類選択 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & " 企業CD = ?"  
    xSql = xSql & " AND 店舗CD = ?"
    xSql = xSql & " AND 部門CD = ?"
    xSql = xSql & " AND 発注分類CD = ?"
    xSql = xSql & " AND 業店判断ﾌﾗｸﾞ = ?"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)	'店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)	'部門CD
    Call xParameterList.AddNumeric(Right(Request("intHatchuBunruiCD"),4), 4, 0)	'発注分類CD
    Call xParameterList.AddNumeric(CfIIf(Request("intHatchuBunruiTempoGyotaiKubun")="1",0,1), 1, 0)	'業店判断ﾌﾗｸﾞ テーブル定義上：業態発注分類→0、店舗発注分類→1　のため、値を反転
	Call csSQLMonitorLog("meisai_ajax.asp", "afCheckBumonHacchuBunrui", xSql, xParameterList)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afCheckBumonHacchuBunrui(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afCheckBumonHacchuBunrui = True
        rBumonHacchuBunruiCheckFlg = True
    Case SQL_DATA_NONE
        afCheckBumonHacchuBunrui = True
        rBumonHacchuBunruiCheckFlg = False
    Case Else 
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function       
    End Select 
    Set xParameterList = Nothing

End Function

Function afValidateExistsBumon()
'************************************************************************
'*  関数名      : afValidateExistsBumon
'*  機能概要    : 店舗の部門存在判定検証処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 部門CDが0の時に呼び出す想定
'*              : 部門マスタが存在するならば、部門の指定は必須なので不正
'*              : 異常時はログ出力＆apProcessingResultへの結果コード設定を実施
'*              : ★★★注意★★★
'*              : この関数を修正する場合、th_order配下の他機能の同名関数も修正が必要
'*              : ・thf020\meisai_ajax.asp ※このファイル
'*              : ・thf170\meisai_ajax_search.asp
'*              : ・thf410\meisai_ctrl.asp
'*  更新履歴    : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
    
    afValidateExistsBumon = False
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM [M_部門] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [終了日付] >= ?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0) '店舗CD
    Call xParameterList.AddVarchar(Request("Select_Common_KitenDay"), 10)   '終了日付
    Call csSQLMonitorLog("meisai_ajax.asp", "afValidateExistsBumon", xSql, xParameterList)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistsBumon(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '不正
        apProcessingResult = G_CON_RESULT_CODE_NG
        Call asErrorLogForParameterShortness("afValidateExistsBumon(meisai_ajax.asp)", "部門の指定は必須です。", apstrLogName)
    Case SQL_DATA_NONE
        'ＯＫ
        afValidateExistsBumon = True
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    Set xParameterList = Nothing
    
End Function

Function afValidateBumonHacchuBunrui()
'************************************************************************
'*  関数名      : afValidateBumonHacchuBunrui
'*  機能概要    : 部門CDと発注分類CDとの妥当性検証処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 部門CDと発注分類CDの両方が指定された時に呼び出す想定
'*              : 部門CDによって発注分類CDが制限されるケースで、定義外の組み合わせならば不正
'*              : 異常時はログ出力＆apProcessingResultへの結果コード設定を実施
'*              : ★★★注意★★★
'*              : この関数を修正する場合、th_order配下の他機能の同名関数も修正が必要
'*              : ・thf020\meisai_ajax.asp ※このファイル
'*              : ・thf110\meisai_ajax.asp
'*              : ・thf170\meisai_ajax_search.asp
'*              : ・thf410\meisai_ctrl.asp
'*  更新履歴    : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
    
    afValidateBumonHacchuBunrui = False
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [発注分類表示制御使用ﾌﾗｸﾞ_部門] = 1"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call csSQLMonitorLog("meisai_ajax.asp", "afValidateBumonHacchuBunrui", xSql, xParameterList)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '検査続行
        xParameterList.Clear()
        
        xSql = "SELECT * FROM [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [部門CD] = ?"
        xSql = xSql & " AND [発注分類CD] = ?"
        xSql = xSql & " AND [業店判断ﾌﾗｸﾞ] = ?"
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0) '店舗CD
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0) '部門CD
        Call xParameterList.AddNumeric(Right(Request("intHatchuBunruiCD"),4), 4, 0) '発注分類CD
        Call xParameterList.AddNumeric(CfIIf(Request("intHatchuBunruiTempoGyotaiKubun")="1",0,1), 1, 0) '業店判断ﾌﾗｸﾞ テーブル定義上：業態発注分類→0、店舗発注分類→1 のため、値を反転
        Call csSQLMonitorLog("meisai_ajax.asp", "afValidateBumonHacchuBunrui", xSql, xParameterList)
        
        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            'ＯＫ
            afValidateBumonHacchuBunrui = True
        Case SQL_DATA_NONE
            '不正
            apProcessingResult = P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE
            Call asErrorLogForParameterShortness("afValidateBumonHacchuBunrui(meisai_ajax.asp)", "選択した部門-発注分類の設定が存在しません。部門CD:" & Request("intBumonCD") & "、発注分類CD:" & Request("intHatchuBunruiCD"), apstrLogName)
        Case Else
            'SQL_NG
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        End Select
    Case SQL_DATA_NONE
        'ＯＫ
        afValidateBumonHacchuBunrui = True
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetMeisaiHyojiKomoku()
'************************************************************************
'*  関数名      : afGetMeisaiHyojiKomoku
'*  機能概要    : 明細表示項目取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xIdx
	Dim xCodeIdx
	Dim xCode
	Dim xGetLen
    Dim xResultCode
	
	Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku1")

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M.部門CD "
    xSql = xSql & "    , M.部門名称 "
    xSql = xSql & "FROM M_部門 AS M WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.店舗CD = ? "
    xSql = xSql & "    AND ISNULL(M.終了日付, '9999/99/99') >= CONVERT(VARCHAR, GETDATE(), 111) "
    If Request("intZenBumonFlag") = 0 Then
        xSql = xSql & "    AND M.部門CD = ? "
    End If

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)	'店舗CD
    If Request("intZenBumonFlag") = 0 Then
	    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)	'部門CD
    End If

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku1", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, apZenBumonTable, "afGetMeisaiHyojiKomoku(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        
        '---------------------------------------------------
        'タブレット全部門(5部門表示)の場合、半角最大18文字表示
        ' ※タブレット横向きで改行をなくすため
        '---------------------------------------------------
        If apblnAllBumon_Tab And xTempCnt = 5 Then

            For xIdx = 0 To xTempCnt - 1 
                xGetLen = 0

                For xCodeIdx = 1 To Len(apZenBumonTable(1,xIdx))
                    '部門名を全角：2byte、半角:1byteで数える
                    xCode = Asc(Mid(apZenBumonTable(1,xIdx), xCodeIdx, 1))
                    If (( xCode >= 0) And (xCode <= 255)) Then
                        xGetLen = xGetLen + 1
                    Else
                        xGetLen = xGetLen + 2
                    End If
                    
                    If xGetLen > 17 Then
                        Exit For
                    End If
                Next
                apZenBumonTable(1,xIdx) = Left(apZenBumonTable(1,xIdx),xCodeIdx)
            Next
        End If
    Case SQL_DATA_NONE
        Redim apZenBumonTable(1,0)
        apZenBumonTable(0,0) = Request("intBumonCD")
        apZenBumonTable(1,0) = ""
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Call csMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku2")

    xParameterList.Clear()
    '発注基本マスタで設定された発注入力用の表示項目データを取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      MNT_発注表示項目.項目ID "
    xSql = xSql & "    , ISNULL(MNT_特別ﾗﾍﾞﾙ置換.置換ﾗﾍﾞﾙ, MNT_発注表示項目.表示項目名) AS 表示項目名 "
    xSql = xSql & "    , MNT_発注表示項目.項目説明DIVID "
    xSql = xSql & "    , MNT_発注表示項目.TBL項目名  "
    xSql = xSql & "FROM MNT_発注表示項目 WITH (NOLOCK)  "
    xSql = xSql & "    INNER JOIN M_企業別発注表示項目設定 WITH (NOLOCK)  "
    xSql = xSql & "        ON M_企業別発注表示項目設定.項目ID = MNT_発注表示項目.項目ID  "
    xSql = xSql & "        AND M_企業別発注表示項目設定.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    xSql = xSql & "    LEFT JOIN MNT_特別ﾗﾍﾞﾙ置換 WITH (NOLOCK) "
    xSql = xSql & "        ON MNT_特別ﾗﾍﾞﾙ置換.元ﾗﾍﾞﾙ = MNT_発注表示項目.表示項目名  "
    xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業CD = M_企業別発注表示項目設定.企業CD  "
    xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業区分 = 3  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MNT_発注表示項目.表示区分 = 1  "
    xSql = xSql & "    AND MNT_発注表示項目.発注週間入力区分 = 0  "
    '発注支援機能を使用しない場合は発注支援関連項目を表示しない
    If apintHatchuAmountPatternCD = 0 Then
        xSql = xSql & "    AND MNT_発注表示項目.発注支援区分 = 0"
    End If
    
    If apblnAllBumon_Tab Then
        xSql = xSql & "    AND MNT_発注表示項目.項目ID IN (" & P_CON_ZENBUMON_TABLE_DISPLAY_ID_CSV & ") "
    ElseIf CLng(Request("intZenBumonFlag")) = 1 Then
        xSql = xSql & "    AND MNT_発注表示項目.項目ID IN (" & P_CON_ZENBUMON_DISPLAY_ID_CSV & ") "
    End If
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_企業別発注表示項目設定.表示順 "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, aparrHatchuHyojiKomoku, "afGetMeisaiHyojiKomoku(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetMeisaiHyojiKomoku = True
    Case SQL_DATA_NONE
        xParameterList.Clear()
        '無い場合は標準表示項目データを取得
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql & "      MNT_発注表示項目.項目ID "
        xSql = xSql & "    , ISNULL(MNT_特別ﾗﾍﾞﾙ置換.置換ﾗﾍﾞﾙ, MNT_発注表示項目.表示項目名) AS 表示項目名 "
        xSql = xSql & "    , MNT_発注表示項目.項目説明DIVID "
        xSql = xSql & "    , MNT_発注表示項目.TBL項目名  "
        xSql = xSql & "FROM MNT_発注表示項目 WITH (NOLOCK) "
        xSql = xSql & "    LEFT JOIN MNT_特別ﾗﾍﾞﾙ置換 WITH (NOLOCK) "
        xSql = xSql & "        ON MNT_特別ﾗﾍﾞﾙ置換.元ﾗﾍﾞﾙ = MNT_発注表示項目.表示項目名  "
        xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業CD = ? "
	    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
        xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業区分 = 3  "
        xSql = xSql & "WHERE "
        xSql = xSql & "    MNT_発注表示項目.表示区分 = 1  "
        xSql = xSql & "    AND MNT_発注表示項目.発注週間入力区分 = 0  "
        xSql = xSql & "    AND MNT_発注表示項目.標準表示項目区分 <> 0 "
        If apblnAllBumon_Tab Then
            xSql = xSql & "    AND MNT_発注表示項目.項目ID IN (" & P_CON_ZENBUMON_TABLE_DISPLAY_ID_CSV & ") "
        ElseIf CLng(Request("intZenBumonFlag")) = 1 Then
            xSql = xSql & "    AND MNT_発注表示項目.項目ID IN (" & P_CON_ZENBUMON_DISPLAY_ID_CSV & ") "
        End If
        xSql = xSql & "ORDER BY "
        xSql = xSql & "    MNT_発注表示項目.表示順 "

		Call csSQLMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku2", xSql, xParameterList)

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, aparrHatchuHyojiKomoku, "afGetMeisaiHyojiKomoku(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            afGetMeisaiHyojiKomoku = True
        Case SQL_DATA_NONE
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA
        Case Else
            'SQL_NG
		    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        End Select

    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afCreateWorkData
'*  機能概要    : ワークデータ作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.11.19  即受け追加発注対応 by森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afCreateWorkData()
    '【食材データ取得用】
    Dim xArrShokuzaiData()  '食材データ配列
    Dim xResultValue        '戻り値

    '【配送可能な配送パターン取得用】
    Dim xargShiiresakiCD                '引数用仕入先CD(引継ぎ仕入先CD=0の場合、"")
    Dim xargHaisoBumonCD                '引数用配送部門CD(引継ぎ配送部門CD=0の場合、"")
    Dim xHaisoPatternList_Shiiresaki()  '仕入先の配送パターン配列
    Dim xHaisoPatternCount_Shiiresaki   '仕入先の配送パターン件数
    Dim xHaisoPatternList_HaisoBumon()  '配送部門の配送パターン配列
    Dim xHaisoPatternCount_HaisoBumon   '配送部門の配送パターン件数
    Dim xHaisoPatternList_HaisoOK       '配送可能な配送パターン配列
    
    Dim xcurKakeritsu    '掛率（前週同曜日実績から発注量を算出する際に使用）
    
    xcurKakeritsu = 1

	Call csMonitorLog("meisai_ajax.asp", "afCreateWorkData")

    '-----------------------------
    ' 食材データを取得
    '-----------------------------
    xResultValue = apObjVbs_Order.cfGetShokuzaiData(Request("intTenpoCD") _
                                                   ,Request("intBumonCD") _
                                                   ,Request("intZenBumonFlag") _
                                                   ,Request("strHatchuSoteibi") _
                                                   ,Request("strNohimbi") _
                                                   ,aparrHatchuHyojiKomoku _
                                                   ,Request("intHatchuBunruiTempoGyotaiKubun") _
                                                   ,Request("intHatchuBunruiCD") _
                                                   ,Request("intDaiBunruiCD") _
                                                   ,Request("intChuBunruiCD") _
                                                   ,Request("lngShiiresakiCD") _
                                                   ,Request("intHaisoBumonCD") _
                                                   ,Request("intHaisoPatternCD") _
                                                   ,Request("strKigyoShokuzaiCD_From") _
                                                   ,Request("strKigyoShokuzaiCD_To") _
                                                   ,Request("strKigyoShokuzaiCD_Multi") _
                                                   ,Request("intShokuzaiCD_ShiteiKubun") _
                                                   ,apTempShokuzaiMeisho _
                                                   ,Request("lngMaxDisplayCount") _
                                                   ,xArrShokuzaiData)
    Select Case xResultValue
    Case -99
        apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    Case 0
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
        Exit Function
    Case Else
        If xResultValue > CLng(Request("lngMaxDisplayCount")) Then
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER
            Exit Function
        End If
    End Select

    '--------------------------------
    ' 配送可能な配送パターンを取得
    '--------------------------------
    ' 仕入先の配送パターンデータを取得
    If CLng(Request("intHaisoBumonCD")) = 0 Then
        '※検索部の仕入先リストで、配送部門が選択されている場合は処理しない
        If CLng(Request("lngShiiresakiCD")) = 0 Then
            xargShiiresakiCD = ""
        Else
            xargShiiresakiCD = Request("lngShiiresakiCD")
        End If
        '配送ﾊﾟﾀｰﾝ毎の配送設定情報を取得
        '（即受追加発注時も通常と同じ階層にデータがあるので通常の配送情報を取得する）
        xHaisoPatternCount_Shiiresaki = apObjVbs_Order.cfGetShiiresakiHaisoPattern(Request("strWorkCreateDateTime_THF100") _
                                                                                  ,Session("Wk_ComCd") _
                                                                                  ,Request("intTenpoCD") _
                                                                                  ,Request("intBumonCD") _
                                                                                  ,Request("strHatchuSoteibi") _
                                                                                  ,xargShiiresakiCD _
                                                                                  ,Request("intHaisoPatternCD") _
                                                                                  ,Request("strNohimbi") _
                                                                                  ,Request("strSenimoto") _
                                                                                  ,xHaisoPatternList_Shiiresaki)
        Select Case xHaisoPatternCount_Shiiresaki
        Case -99    '処理エラー
            apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        Case 0      'データ無し
        Case Else   'データ有り
            '配送可能な配送パターン配列にセット
            If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then
                '◆通常発注の場合◆
                If Not afSetHaisoPatternList_HaisoOK(True,xHaisoPatternList_Shiiresaki,xHaisoPatternList_HaisoOK) Then
                    Exit Function
                End If
            Else
                '◆即受追加発注の場合◆
                If Not afSetHaisoPatternList_HaisoOK_Tuika(True,xHaisoPatternList_Shiiresaki,xHaisoPatternList_HaisoOK) Then
                    Exit Function
                End If
            End If
        End Select
        
    End If

    ' 配送部門の配送パターンデータを取得
    If CLng(Request("lngShiiresakiCD")) = 0 Then
        '※検索部の仕入先リストで、仕入先が選択されている場合は処理しない
        If CLng(Request("intHaisoBumonCD")) = 0 Then
            xargHaisoBumonCD = ""
        Else
            xargHaisoBumonCD = Request("intHaisoBumonCD")
        End If
        '配送ﾊﾟﾀｰﾝ毎の配送設定情報を取得
        '（即受追加発注時も通常と同じ階層にデータがあるので通常の配送情報を取得する）
        xHaisoPatternCount_HaisoBumon = apObjVbs_Order.cfGetHaisobumonHaisoPattern(Request("strWorkCreateDateTime_THF100") _
                                                                                  ,Session("Wk_ComCd") _
                                                                                  ,Request("intTenpoCD") _
                                                                                  ,Request("intBumonCD") _
                                                                                  ,Request("strHatchuSoteibi") _
                                                                                  ,xargHaisoBumonCD _
                                                                                  ,Request("intHaisoPatternCD") _
                                                                                  ,Request("strNohimbi") _
                                                                                  ,Request("strSenimoto") _
                                                                                  ,xHaisoPatternList_HaisoBumon)
        Select Case xHaisoPatternCount_HaisoBumon
        Case -99    '処理エラー
            apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        Case 0      'データ無し
        Case Else   'データ有り
            '配送可能な配送パターン配列にセット
            If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then
                '◆通常発注の場合◆
                If Not afSetHaisoPatternList_HaisoOK(False,xHaisoPatternList_HaisoBumon,xHaisoPatternList_HaisoOK) Then
                    Exit Function
                End If
            Else
                '◆即受追加発注の場合◆
                If Not afSetHaisoPatternList_HaisoOK_Tuika(False,xHaisoPatternList_HaisoBumon,xHaisoPatternList_HaisoOK) Then
                    Exit Function
                End If
            End If
        End Select
    End If

    '配送可能な配送パターンが無い場合は検索データ無し
    If Not IsArray(xHaisoPatternList_HaisoOK) Then
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
        Exit Function
    End If

    '-----------------------------------------------
    ' 発注入力用ワークテーブルに登録
    '-----------------------------------------------
    If Not afInsertWH_HatchuNyuryokuKoshin2014(xArrShokuzaiData,xHaisoPatternList_HaisoOK) Then
        Exit Function
    End If
    
    '-----------------------------------------------
    ' 掛率の取得
    ' (前週同曜日実績を自動表示する かつ 発注支援機能を使用しない場合のみ)
    '-----------------------------------------------
    If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then
        If Not afGetKakeritsu(xcurKakeritsu) Then
		    Exit Function
        End If
    End If

    '-----------------------------------------------
    ' 発注実績データを取得し、ワークテーブルを更新する
    '-----------------------------------------------
    If Not afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(xcurKakeritsu) Then
		Exit Function
    End If
    
    '-----------------------------------------------
    ' 発注支援関連項目を取得し、ワークテーブルを更新する
    '（発注支援機能を使用する場合のみ）
    '-----------------------------------------------
    If apintHatchuAmountPatternCD <> 0 Then
        If Not afUpdateHatchuSupportColumn() Then
		    Exit Function
		End If
    End If

    afCreateWorkData = True

End Function

'************************************************************************
'*  関数名      : afSetHaisoPatternList_HaisoOK
'*  機能概要    : 配送パターンをチェックし配送可能な配送パターン配列を生成する
'*  引数        : vShiiresakiFlag            ：仕入先フラグ(True:仕入先、False:配送部門)
'*              : vHaisoPatternList()        ：配送パターンリスト
'*              : vHaisoPatternList_HaisoOK()：配送可能な配送パターンリスト
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Function afSetHaisoPatternList_HaisoOK(ByVal vShiiresakiFlag,ByVal vHaisoPatternList(),ByRef vHaisoPatternList_HaisoOK)
    Dim xIdx
    Dim xDayLoop
    Dim xDayLoopMax
    Dim xNohinbiForCheck_Start  'チェック用納品日(開始日)
    Dim xNohinbiForCheck        'チェック用納品日
    Dim xResult

	Call csMonitorLog("meisai_ajax.asp", "afSetHaisoPatternList_HaisoOK")
    
    If Request("strSenimoto") = "THF100_Circle" Then
        '＠遷移元 = 発注j状況一覧「○」の場合、指定納品日で配送可能かチェック （ループ処理不要）
        xDayLoopMax = 0
        xNohinbiForCheck_Start = Request("strNohimbi")
    ElseIf Request("strSenimoto") = "THF100_Input" Then
        '＠遷移元 = 発注j状況一覧「入力」の場合、発注日～7日分の直近納品日を取得し配送可能かチェック
        xDayLoopMax = 6
        xNohinbiForCheck_Start = Request("strHatchuSoteibi")
    Else
        '＠遷移元 = メニュー OR (発注条件設定) の場合、発注日～４週間先までの間で直近納品日を取得し配送可能かチェック
        xDayLoopMax = 27
        xNohinbiForCheck_Start = Request("strHatchuSoteibi")
    End If

    '配送パターン単位でループ
    For xIdx = 0 To Ubound(vHaisoPatternList,2)
        'チェック用納品日を1日ずつ加算しながらループ
        For xDayLoop = 0 To xDayLoopMax
            xNohinbiForCheck = Format(DateAdd("d",xDayLoop,xNohinbiForCheck_Start),"yyyy/mm/dd")
            If vShiiresakiFlag Then
                '仕入先の場合
                '指定の仕入先配送パターンが指定納品日で配送可能かチェックする
                xResult = apObjVbs_Order.cfCheckShiiresakiHaisoPossible(apstrCreateDateTime _
                                                                       ,Request("strWorkCreateDateTime_THF100") _
                                                                       ,Session("Wk_ComCd") _
                                                                       ,Request("intTenpoCD") _
                                                                       ,Request("intBumonCD") _
                                                                       ,vHaisoPatternList(0,xIdx) _
                                                                       ,vHaisoPatternList(5,xIdx) _
                                                                       ,vHaisoPatternList(6,xIdx) _
                                                                       ,vHaisoPatternList(1,xIdx) _
                                                                       ,vHaisoPatternList(2,xIdx) _
                                                                       ,vHaisoPatternList(3,xIdx) _
                                                                       ,vHaisoPatternList(4,xIdx) _
                                                                       ,xNohinbiForCheck _
                                                                       ,Request("strHatchuSoteibi") _
                                                                       ,Request("strSenimoto") _
                                                                       ,vHaisoPatternList_HaisoOK)
                Select Case xResult
                Case -99    '処理エラー
                    apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)                 
                    Exit Function
                Case 0      '配送不可
                Case 1      '配送可能
                    If Request("strSenimoto") <> "THF100_Input" Then
                        Exit For
                    End If
                End Select
            Else
                '配送部門の場合
                '指定の配送部門配送パターンが指定納品日で配送可能かチェックする
                xResult = apObjVbs_Order.cfCheckHaisobumonHaisoPossible(apstrCreateDateTime _
                                                                       ,Request("strWorkCreateDateTime_THF100") _
                                                                       ,Session("Wk_ComCd") _
                                                                       ,Request("intTenpoCD") _
                                                                       ,Request("intBumonCD") _
                                                                       ,vHaisoPatternList(6,xIdx) _
                                                                       ,vHaisoPatternList(0,xIdx) _
                                                                       ,vHaisoPatternList(5,xIdx) _
                                                                       ,vHaisoPatternList(1,xIdx) _
                                                                       ,vHaisoPatternList(2,xIdx) _
                                                                       ,vHaisoPatternList(3,xIdx) _
                                                                       ,vHaisoPatternList(4,xIdx) _
                                                                       ,xNohinbiForCheck _
                                                                       ,Request("strHatchuSoteibi") _
                                                                       ,Request("strSenimoto") _
                                                                       ,vHaisoPatternList_HaisoOK)
                Select Case xResult
                Case -99    '処理エラー
                    apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                    Exit Function
                Case 0      '配送不可
                Case 1      '配送可能
                    Exit For
                End Select
            End If
        Next
    Next

    afSetHaisoPatternList_HaisoOK = True
End Function

'************************************************************************
'*  関数名      : afSetHaisoPatternList_HaisoOK_Tuika
'*  機能概要    : 配送パターンをチェックし配送可能な配送パターン配列を生成する(即受追加発注用)
'*  引数        : vShiiresakiFlag            ：仕入先フラグ(True:仕入先、False:配送部門)
'*              : vHaisoPatternList()        ：配送パターンリスト
'*              : rHaisoPatternList_HaisoOK()：配送可能な配送パターンリスト
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 共通関数"cfCheckShiiresakiHaisoPossible()"を基に作成
'*  更新履歴    : Rev 14.11.19 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afSetHaisoPatternList_HaisoOK_Tuika(ByVal vShiiresakiFlag,ByVal vHaisoPatternList(),ByRef rHaisoPatternList_HaisoOK)
    Dim xSql
    Dim xNohinbiForCheck        'チェック用納品日
    Dim xHatchuSoteibi          '発注想定日
    Dim xResult
    Dim xDummy
    Dim xHatchubiKirikaeJikan
    Dim xResultCode
    
    afSetHaisoPatternList_HaisoOK_Tuika = False
    
    Call csMonitorLog("meisai_ajax.asp", "afSetHaisoPatternList_HaisoOK_Tuika")
    
    xNohinbiForCheck = cfFormatDateYMD(Request("strNohimbi"))
    xHatchuSoteibi   = cfFormatDateYMD(Request("strHatchuSoteibi"))
    
    If vShiiresakiFlag Then
       '仕入先の場合
       '指定の仕入先配送パターンの最終発注日締時間を取得する
       xResult = apObjVbs_Order.cfGetShiiresakiHacchuDateTime_Tuika(Session("Wk_ComCd") _
                                                                   ,Request("intTenpoCD") _
                                                                   ,vHaisoPatternList(0,0) _
                                                                   ,vHaisoPatternList(6,0) _
                                                                   ,vHaisoPatternList(1,0) _
                                                                   ,vHaisoPatternList(2,0) _
                                                                   ,vHaisoPatternList(3,0) _
                                                                   ,vHaisoPatternList(4,0) _
                                                                   ,xNohinbiForCheck _
                                                                   ,xDummy _
                                                                   ,xDummy)
    Else
        '配送部門の場合
        '指定の配送部門配送パターンの最終発注日締時間を取得する
        xResult = apObjVbs_Order.cfGetHaisobumonHacchuDateTime_Tuika(Session("Wk_ComCd") _
                                                                   ,Request("intTenpoCD") _
                                                                   ,vHaisoPatternList(6,0) _
                                                                   ,vHaisoPatternList(0,0) _
                                                                   ,vHaisoPatternList(1,0) _
                                                                   ,vHaisoPatternList(2,0) _
                                                                   ,vHaisoPatternList(3,0) _
                                                                   ,vHaisoPatternList(4,0) _
                                                                   ,xNohinbiForCheck _
                                                                   ,xDummy _
                                                                   ,xDummy)
    End If
    
    Select Case CStr(xResult)
    Case "-99"      '処理エラー
        apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    Case "99:99"    '配送不可
    Case Else
        xSql = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE ID = 1"
        xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xHatchubiKirikaeJikan, "afSetHaisoPatternList_HaisoOK_Tuika(meisai_ajax.asp)", apstrLogName,apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            If xHatchubiKirikaeJikan >= Right(xResult,5) Then
                '取得値．発注日切替時間 >= ＠戻り値．時刻部分 の場合

                '取得した発注締時間の発注日が発注想定日未満の場合は配送不可
                If  Format(xResult,"yyyy/mm/dd") < xHatchuSoteibi Then
            	    '配送不可
            	    afSetHaisoPatternList_HaisoOK_Tuika = True
                    Exit Function
                End If

                '取得した発注締時間+1日がシステム日時以下の場合は配送不可
                If  Format(DateAdd("d",1,xResult),"yyyy/mm/dd") & " " & Format(xResult,"hh:nn") <= Format(cfSetDatetime(),"yyyy/mm/dd") & " " & Format(cfSetDatetime(),"hh:nn") Then
            	    '配送不可
            	    afSetHaisoPatternList_HaisoOK_Tuika = True
                    Exit Function
                End If
            Else
                '取得した発注締時間の発注日が発注想定日未満の場合は配送不可
                If  Format(xResult,"yyyy/mm/dd") < xHatchuSoteibi Then
            	    '配送不可
            	    afSetHaisoPatternList_HaisoOK_Tuika = True
                    Exit Function
                End If

                '取得した発注締時間がシステム日時以下の場合は配送不可
                If  xResult <= Format(cfSetDatetime(),"yyyy/mm/dd") & " " & Format(cfSetDatetime(),"hh:nn") Then
            	    '配送不可
            	    afSetHaisoPatternList_HaisoOK_Tuika = True
                    Exit Function
                End If
		    End If
        Case SQL_DATA_NONE
            apProcessingResult = G_CON_RESULT_CODE_NG
            Exit Function
        Case Else
            'SQL_NG
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        End Select

        '配送可能
        Redim rHaisoPatternList_HaisoOK(10,0)
        If vShiiresakiFlag Then
            '仕入先の場合
            rHaisoPatternList_HaisoOK( 0,0) = vHaisoPatternList(0,0)                 '仕入先CD
            rHaisoPatternList_HaisoOK( 1,0) = vHaisoPatternList(5,0)                 '仕入先名称
            rHaisoPatternList_HaisoOK( 2,0) = vHaisoPatternList(6,0)                 '営業所CD
            rHaisoPatternList_HaisoOK( 3,0) = vHaisoPatternList(1,0)                 '配送ﾊﾟﾀｰﾝCD
            rHaisoPatternList_HaisoOK( 4,0) = vHaisoPatternList(2,0)                 '配送ﾊﾟﾀｰﾝ営業所CD
            rHaisoPatternList_HaisoOK( 5,0) = vHaisoPatternList(3,0)                 '配送ﾊﾟﾀｰﾝ店舗CD
            rHaisoPatternList_HaisoOK( 6,0) = xNohinbiForCheck                       '納品日
            rHaisoPatternList_HaisoOK( 7,0) = apObjVbs_Order.cfGetHatchuSoteibi()    '発注日
            rHaisoPatternList_HaisoOK( 8,0) = 0                                      '配送部門CD
            rHaisoPatternList_HaisoOK( 9,0) = 0                                      '配送区分(0:仕入先、1:配送部門)
            rHaisoPatternList_HaisoOK(10,0) = Weekday(Left(xResult,10))              '発注曜日
        Else
            '配送部門の場合
            rHaisoPatternList_HaisoOK( 0,0) = 999999999                                 '仕入先CD
            rHaisoPatternList_HaisoOK( 1,0) = vHaisoPatternList(5,0)                    '配送部門名称
            rHaisoPatternList_HaisoOK( 2,0) = 0                                         '営業所CD
            rHaisoPatternList_HaisoOK( 3,0) = vHaisoPatternList(1,0)                    '配送ﾊﾟﾀｰﾝCD
            rHaisoPatternList_HaisoOK( 4,0) = vHaisoPatternList(2,0)                    '配送ﾊﾟﾀｰﾝ地区CD
            rHaisoPatternList_HaisoOK( 5,0) = vHaisoPatternList(3,0)                    '配送ﾊﾟﾀｰﾝ店舗CD
            rHaisoPatternList_HaisoOK( 6,0) = xNohinbiForCheck                          '納品日
            rHaisoPatternList_HaisoOK( 7,0) = apObjVbs_Order.cfGetHatchuSoteibi()       '発注日
            rHaisoPatternList_HaisoOK( 8,0) = vHaisoPatternList(0,0)                    '配送部門CD
            rHaisoPatternList_HaisoOK( 9,0) = 1                                         '配送区分(0:仕入先、1:配送部門)
            rHaisoPatternList_HaisoOK(10,0) = Weekday(Left(xResult,10))                 '発注曜日
                
        End If

    End Select
    
    afSetHaisoPatternList_HaisoOK_Tuika = True

End Function

'************************************************************************
'*  関数名      : afInsertWH_HatchuNyuryokuKoshin2014
'*  機能概要    : ワークテーブル登録
'*  引数        : vArrShokuzaiData         ：食材データ配列
'*              : vHaisoPatternList_HaisoOK：配送可能な配送パターン配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14. 3.27 発注量制限数追加 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】ワークテーブル事前削除処理を追加・一括INSERTの導入 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
Function afInsertWH_HatchuNyuryokuKoshin2014(ByVal vArrShokuzaiData,ByVal vHaisoPatternList_HaisoOK)
    Const DIFF_COUNT = 36   'パラメータの個数
    Dim xIdx_Shokuzai
    Dim xIdx_HaisoPattern
    Dim xIdx_Bumon
    Dim xParamTbl()
    Dim xParamIdx
    Dim xSql
    Dim xTempCnt
    Dim xParameterCount
    Dim xParameterList
    Dim xResultCode

    '単価計算用
    Dim xTempNohinbi                        '納品日
    Dim xTempHanseihinKubun                 '半製品区分
    Dim xTempHaisoBumonCD                   '配送部門CD
    Dim xTempTenpoTankaTekiyoFlag           '店舗単価適用ﾌﾗｸﾞ
    Dim xTempTenpoBaika                     '店舗売価
    Dim xTempHonbuBaika                     '本部売価
    Dim xTempShinFurikaeTankaKaishibi       '新振替単価開始日
    Dim xTempFurikaeTankaTekiyoKubun        '振替単価適用区分
    Dim xTempFurikaeTanka                   '振替単価
    Dim xTempShinFurikaeTankaTekiyoKubun    '新振替単価適用区分
    Dim xTempShinFurikaeTanka               '新振替単価
    Dim xTempShinHanseihinKaishibi          '新半製品開始日
    Dim xTempHanseihinGenka                 '半製品原価
    Dim xTempShinHanseihinGenka             '新半製品原価
    Dim xTempTanka                          '単価
    Dim xTempHatyuTanka                     '発注単価

    xParamIdx = 0
    Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax.asp", "afInsertWH_HatchuNyuryokuKoshin2014")
    
    '事前削除
    xSql = ""
    xSql = xSql & "DELETE FROM WH_発注入力更新2014"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)                             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                              'AspitID
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear
    xSql = ""
    xSql = xSql & "DELETE FROM WH_発注F_前回発注"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)                             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                              'AspitID
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", apstrLogName,apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '配送OKの配送パターン単位でループ
    For xIdx_HaisoPattern = 0 To Ubound(vHaisoPatternList_HaisoOK,2)
        For xIdx_Shokuzai = 0 To Ubound(vArrShokuzaiData,2)
            '配送情報が一致するかチェック
            '仕入先  (配送パターン配列.配送区分 = 0)の場合、仕入先CD、  配送パターンCD    が一致すること、食材データに配送部門が指定されていないこと
            '配送部門(配送パターン配列.配送区分 = 1)の場合、配送部門CD、本部配送パターンCDが一致すること

            '配送ﾊﾟﾀｰﾝCDがNULLの場合、0に置き換え
            If IsNull(vArrShokuzaiData(22,xIdx_Shokuzai)) Then
                vArrShokuzaiData(22,xIdx_Shokuzai) = 0
            End If  

            If    (vHaisoPatternList_HaisoOK(9,xIdx_HaisoPattern) = 0 _
                   And CLng(vHaisoPatternList_HaisoOK(0,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(11,xIdx_Shokuzai)) _
                   And CLng(vHaisoPatternList_HaisoOK(3,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(22,xIdx_Shokuzai))) _
                   And CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) = 0 _
               Or (vHaisoPatternList_HaisoOK(9,xIdx_HaisoPattern) = 1 _
                   And CLng(vHaisoPatternList_HaisoOK(8,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) _
                   And CLng(vHaisoPatternList_HaisoOK(3,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(22,xIdx_Shokuzai))) Then

                   xTempNohinbi = vHaisoPatternList_HaisoOK(6,xIdx_HaisoPattern)    '納品日

                '＠配送パターン配列．納品日 が ＠食材データ配列の開始日、終了日内であるかチェック
                '開始日 <= 納品日 < 終了日
                If vArrShokuzaiData(24,xIdx_Shokuzai) <= xTempNohinbi _
                   And xTempNohinbi < vArrShokuzaiData(25,xIdx_Shokuzai) Then

                   '単価を計算
                    xTempHanseihinKubun              = CLng(vArrShokuzaiData(26,xIdx_Shokuzai)) '半製品区分
                    xTempHaisoBumonCD                = CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) '配送部門CD
                    xTempTenpoTankaTekiyoFlag        = CLng(vArrShokuzaiData(27,xIdx_Shokuzai)) '店舗単価適用ﾌﾗｸﾞ
                    xTempTenpoBaika                  = CCur(vArrShokuzaiData(28,xIdx_Shokuzai)) '店舗売価
                    xTempHonbuBaika                  = CCur(vArrShokuzaiData(29,xIdx_Shokuzai)) '本部売価
                    xTempShinFurikaeTankaKaishibi    = vArrShokuzaiData(30,xIdx_Shokuzai)       '新振替単価開始日
                    xTempFurikaeTankaTekiyoKubun     = CLng(vArrShokuzaiData(31,xIdx_Shokuzai)) '振替単価適用区分
                    xTempFurikaeTanka                = CCur(vArrShokuzaiData(32,xIdx_Shokuzai)) '振替単価
                    xTempShinFurikaeTankaTekiyoKubun = CLng(vArrShokuzaiData(33,xIdx_Shokuzai)) '新振替単価適用区分
                    xTempShinFurikaeTanka            = CCur(vArrShokuzaiData(34,xIdx_Shokuzai)) '新振替単価
                    xTempShinHanseihinKaishibi       = vArrShokuzaiData(35,xIdx_Shokuzai)       '新半製品開始日
                    xTempHanseihinGenka              = CCur(vArrShokuzaiData(36,xIdx_Shokuzai)) '半製品原価
                    xTempShinHanseihinGenka          = CCur(vArrShokuzaiData(37,xIdx_Shokuzai)) '新半製品原価

                    Select Case xTempHanseihinKubun '半製品区分
                    Case 0  '食材の場合
                        Select Case xTempHaisoBumonCD '配送部門CD
                        Case 0      '仕入先の場合
                            Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                            Case 1      '店舗単価適用する
                                xTempTanka = xTempTenpoBaika
                            Case Else   '店舗単価適用しない
                                xTempTanka = xTempHonbuBaika
                            End Select
                        Case Else   '配送部門の場合
                            If xTempNohinbi < xTempShinFurikaeTankaKaishibi Then
                                '納品日 < 新振替単価開始日
                                Select Case xTempFurikaeTankaTekiyoKubun '振替単価適用区分
                                Case 0  'UP率
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka * (1 + xTempFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka + xTempFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempFurikaeTanka
                                End Select
                            Else
                                '新振替単価開始日 <= 納品日
                                Select Case xTempShinFurikaeTankaTekiyoKubun '新振替単価適用区分
                                Case 0  'UP率
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka * (1 + xTempShinFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    Select Case xTempTenpoTankaTekiyoFlag '店舗単価適用ﾌﾗｸﾞ
                                    Case 1      '店舗単価適用する
                                        xTempTanka = xTempTenpoBaika
                                    Case Else   '店舗単価適用しない
                                        xTempTanka = xTempHonbuBaika
                                    End Select
                                    xTempTanka = xTempTanka + xTempShinFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempShinFurikaeTanka
                                End Select
                            End If
                        End Select
                    Case 1  '半製品の場合
                        If xTempNohinbi < xTempShinHanseihinKaishibi Then
                            '納品日 < 新半製品開始日
                            If xTempNohinbi < xTempShinFurikaeTankaKaishibi Then
                                '納品日 < 新振替単価開始日
                                Select Case xTempFurikaeTankaTekiyoKubun '振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempHanseihinGenka * (1 + xTempFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempHanseihinGenka + xTempFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempFurikaeTanka
                                End Select
                            Else
                                '新振替単価開始日 <= 納品日
                                Select Case xTempShinFurikaeTankaTekiyoKubun '新振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempHanseihinGenka * (1 + xTempShinFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempHanseihinGenka + xTempShinFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempShinFurikaeTanka
                                End Select
                            End If
                        Else
                            '新半製品開始日 <= 納品日
                            If xTempNohinbi < xTempShinFurikaeTankaKaishibi Then
                                '納品日 < 新振替単価開始日
                                Select Case xTempFurikaeTankaTekiyoKubun '振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempShinHanseihinGenka * (1 + xTempFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempShinHanseihinGenka + xTempFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempFurikaeTanka
                                End Select
                            Else
                                '新振替単価開始日 <= 納品日
                                Select Case xTempShinFurikaeTankaTekiyoKubun '新振替単価適用区分
                                Case 0  'UP率
                                    xTempTanka = xTempShinHanseihinGenka * (1 + xTempShinFurikaeTanka * 0.01)
                                Case 1  'UP金額
                                    xTempTanka = xTempShinHanseihinGenka + xTempShinFurikaeTanka
                                Case 2  '金額
                                    xTempTanka = xTempShinFurikaeTanka
                                End Select
                            End If
                        End If
                    End Select

                    '単価を小数点第3位で四捨五入(小数点第2位まで表示)
                    xTempTanka = Fix((xTempTanka+0.005)*100)/100

                    '発注単価 = 単価 * 入数
                    xTempHatyuTanka = xTempTanka * vArrShokuzaiData(5,xIdx_Shokuzai)

                    '部門単位でループ
                    For xIdx_Bumon = 0 To Ubound(apZenBumonTable,2)
                        'xParamTbl配列にワークテーブル登録用のパラメータを溜め込む
                        Redim Preserve xParamTbl(DIFF_COUNT - 1, xParamIdx)
                        xParamTbl( 0, xParamIdx) = apstrCreateDateTime                              '作成日時
                        xParamTbl( 1, xParamIdx) = SESSION("AspitID")                               'AspitID
                        xParamTbl( 2, xParamIdx) = Session("Wk_ComCd")                              '企業CD
                        xParamTbl( 3, xParamIdx) = Request("intTenpoCD")                            '店舗CD
                        xParamTbl( 4, xParamIdx) = apZenBumonTable(0,xIdx_Bumon)                    '部門CD
                        xParamTbl( 5, xParamIdx) = vHaisoPatternList_HaisoOK(6,xIdx_HaisoPattern)   '納品日       【配送可能な配送パターン配列】
                        xParamTbl( 6, xParamIdx) = Request("intShiteiKamokuCD")                     '指定科目CD
                        xParamTbl( 7, xParamIdx) = vArrShokuzaiData(0,xIdx_Shokuzai)                '食材CD
                        xParamTbl( 8, xParamIdx) = vArrShokuzaiData(1,xIdx_Shokuzai)                '業者食材CD
                        xParamTbl( 9, xParamIdx) = vArrShokuzaiData(2,xIdx_Shokuzai)                '食材名
                        xParamTbl(10, xParamIdx) = vArrShokuzaiData(3,xIdx_Shokuzai)                '食材ｶﾅ名
                        xParamTbl(11, xParamIdx) = vArrShokuzaiData(4,xIdx_Shokuzai)                '規格
                        xParamTbl(12, xParamIdx) = vArrShokuzaiData(5,xIdx_Shokuzai)                '入数
                        xParamTbl(13, xParamIdx) = vArrShokuzaiData(38,xIdx_Shokuzai)               '発注量制限数
                        xParamTbl(14, xParamIdx) = vArrShokuzaiData(6,xIdx_Shokuzai)                '小数発注
                        xParamTbl(15, xParamIdx) = vArrShokuzaiData(7,xIdx_Shokuzai)                '発注単位
                        xParamTbl(16, xParamIdx) = vArrShokuzaiData(8,xIdx_Shokuzai)                '単価単位
                        xParamTbl(17, xParamIdx) = xTempHatyuTanka                                  '発注単価
                        xParamTbl(18, xParamIdx) = xTempTanka                                       '単価
                        If CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) = 0 Then
                            xParamTbl(19, xParamIdx) = vArrShokuzaiData(11,xIdx_Shokuzai)           '仕入先CD
                        Else
                            '配送部門の食材は0固定
                            xParamTbl(19, xParamIdx) = 0                                            '仕入先CD
                        End If
                        xParamTbl(20, xParamIdx) = vArrShokuzaiData(12,xIdx_Shokuzai)               '配送部門CD
                        xParamTbl(21, xParamIdx) = vArrShokuzaiData(13,xIdx_Shokuzai)               '仕入先名
                        xParamTbl(22, xParamIdx) = vHaisoPatternList_HaisoOK(2,xIdx_HaisoPattern)   '営業所CD     【配送可能な配送パターン配列】
                        xParamTbl(23, xParamIdx) = vArrShokuzaiData(14,xIdx_Shokuzai)               '大分類CD
                        xParamTbl(24, xParamIdx) = vArrShokuzaiData(15,xIdx_Shokuzai)               '大分類名
                        xParamTbl(25, xParamIdx) = vArrShokuzaiData(16,xIdx_Shokuzai)               '科目CD
                        xParamTbl(26, xParamIdx) = vArrShokuzaiData(17,xIdx_Shokuzai)               '中分類CD
                        xParamTbl(27, xParamIdx) = vArrShokuzaiData(18,xIdx_Shokuzai)               '中分類名
                        xParamTbl(28, xParamIdx) = vArrShokuzaiData(19,xIdx_Shokuzai)               '発注分類CD
                        xParamTbl(29, xParamIdx) = vArrShokuzaiData(20,xIdx_Shokuzai)               '優先順位
                        xParamTbl(30, xParamIdx) = vArrShokuzaiData(21,xIdx_Shokuzai)               '食材表示指定色
                        xParamTbl(31, xParamIdx) = vArrShokuzaiData(22,xIdx_Shokuzai)               '配送ﾊﾟﾀｰﾝCD
                        xParamTbl(32, xParamIdx) = vArrShokuzaiData(23,xIdx_Shokuzai)               '配送ﾊﾟﾀｰﾝ名称
                        xParamTbl(33, xParamIdx) = vHaisoPatternList_HaisoOK(7,xIdx_HaisoPattern)   '発注日       【配送可能な配送パターン配列】
                        xParamTbl(34, xParamIdx) = 0                                                '更新ﾌﾗｸﾞ
                        xParamTbl(35, xParamIdx) = Session("LogonID")                               'ﾕｰｻﾞID
                        xParamIdx = xParamIdx + 1
                    Next 'xIdx_Bumon
                End If
            End If
        Next 'xIdx_Shokuzai
    Next 'xIdx_HaisoPattern
    
    If xParamIdx = 0 Then
        afInsertWH_HatchuNyuryokuKoshin2014 = True
        Exit Function
    End If
    
    xParamIdx = 0
    Do While True
        xParameterList.Clear
        'SQL文(ワークテーブルに登録)
        xSql = ""
        xSql = xSql & "INSERT INTO WH_発注入力更新2014 (  "
        xSql = xSql & "    WH_発注入力更新2014.作成日時 "
        xSql = xSql & "    , WH_発注入力更新2014.AspitID "
        xSql = xSql & "    , WH_発注入力更新2014.企業CD "
        xSql = xSql & "    , WH_発注入力更新2014.店舗CD "
        xSql = xSql & "    , WH_発注入力更新2014.部門CD "
        xSql = xSql & "    , WH_発注入力更新2014.納品日 "
        xSql = xSql & "    , WH_発注入力更新2014.指定科目CD "
        xSql = xSql & "    , WH_発注入力更新2014.食材CD "
        xSql = xSql & "    , WH_発注入力更新2014.業者食材CD "
        xSql = xSql & "    , WH_発注入力更新2014.食材名 "
        xSql = xSql & "    , WH_発注入力更新2014.食材ｶﾅ名 "
        xSql = xSql & "    , WH_発注入力更新2014.規格 "
        xSql = xSql & "    , WH_発注入力更新2014.入数 "
        xSql = xSql & "    , WH_発注入力更新2014.発注量制限数 "
        xSql = xSql & "    , WH_発注入力更新2014.小数発注 "
        xSql = xSql & "    , WH_発注入力更新2014.発注単位 "
        xSql = xSql & "    , WH_発注入力更新2014.単価単位 "
        xSql = xSql & "    , WH_発注入力更新2014.発注単価 "
        xSql = xSql & "    , WH_発注入力更新2014.単価 "
        xSql = xSql & "    , WH_発注入力更新2014.仕入先CD "
        xSql = xSql & "    , WH_発注入力更新2014.配送部門CD "
        xSql = xSql & "    , WH_発注入力更新2014.仕入先名 "
        xSql = xSql & "    , WH_発注入力更新2014.営業所CD "
        xSql = xSql & "    , WH_発注入力更新2014.大分類CD "
        xSql = xSql & "    , WH_発注入力更新2014.大分類名 "
        xSql = xSql & "    , WH_発注入力更新2014.科目CD "
        xSql = xSql & "    , WH_発注入力更新2014.中分類CD "
        xSql = xSql & "    , WH_発注入力更新2014.中分類名 "
        xSql = xSql & "    , WH_発注入力更新2014.発注分類CD "
        xSql = xSql & "    , WH_発注入力更新2014.優先順位 "
        xSql = xSql & "    , WH_発注入力更新2014.食材表示指定色 "
        xSql = xSql & "    , WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "    , WH_発注入力更新2014.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "    , WH_発注入力更新2014.発注日 "
        xSql = xSql & "    , WH_発注入力更新2014.更新ﾌﾗｸﾞ "
        xSql = xSql & "    , WH_発注入力更新2014.ﾕｰｻﾞID "
        xSql = xSql & ")"
        xSql = xSql & " VALUES "
        
        xParameterCount = 0
        Do While True
            '１回のパラメータ項目はDIFF_COUNT＝36個
            If xParameterCount + DIFF_COUNT < 2100 Then
                'パラメータ追加可能
                If xParameterCount > 0 Then
                    xSql = xSql & " , "
                End If
            Else
                'パラメータ追加不可
                If apblnConst_DebugMode Then
                    Call csOutputLogTxt(err.number, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp): xParameterCount＝" & xParameterCount, "Debug", apstrLogName)
                End If
                Exit Do
            End If
            
            xSql = xSql & "("
            xSql = xSql & "    ?"   '作成日時
            xSql = xSql & "    , ?" 'AspitID
            xSql = xSql & "    , ?" '企業CD
            xSql = xSql & "    , ?" '店舗CD
            xSql = xSql & "    , ?" '部門CD
            xSql = xSql & "    , ?" '納品日
            xSql = xSql & "    , ?" '指定科目CD
            xSql = xSql & "    , ?" '食材CD
            If Not ISNULL(xParamTbl(8, xParamIdx)) Then
                xSql = xSql & "  , ?"  '業者食材CD
            Else
                xSql = xSql & "  , ''" '業者食材CD（NULLの場合、空文字を登録）
            End If
            xSql = xSql & "    , ?" '食材名
            xSql = xSql & "    , ?" '食材ｶﾅ名
            xSql = xSql & "    , ?" '規格
            xSql = xSql & "    , ?" '入数
            xSql = xSql & "    , ?" '発注量制限数
            xSql = xSql & "    , ?" '小数発注
            xSql = xSql & "    , ?" '発注単位
            xSql = xSql & "    , ?" '単価単位
            xSql = xSql & "    , ?" '発注単価
            xSql = xSql & "    , ?" '単価
            xSql = xSql & "    , ?" '仕入先CD
            xSql = xSql & "    , ?" '配送部門CD
            xSql = xSql & "    , ?" '仕入先名
            xSql = xSql & "    , ?" '営業所CD
            xSql = xSql & "    , ?" '大分類CD
            xSql = xSql & "    , ?" '大分類名
            xSql = xSql & "    , ?" '科目CD
            xSql = xSql & "    , ?" '中分類CD
            xSql = xSql & "    , ?" '中分類名
            xSql = xSql & "    , ?" '発注分類CD
            xSql = xSql & "    , ?" '優先順位
            xSql = xSql & "    , ?" '食材表示指定色
            xSql = xSql & "    , ?" '配送ﾊﾟﾀｰﾝCD
            xSql = xSql & "    , ?" '配送ﾊﾟﾀｰﾝ名称
            xSql = xSql & "    , ?" '発注日
            xSql = xSql & "    , ?" '更新ﾌﾗｸﾞ
            xSql = xSql & "    , ?" 'ﾕｰｻﾞID
            xSql = xSql & ")  "
            Call xParameterList.AddVarchar( xParamTbl( 0, xParamIdx), 19)   '作成日時
            Call xParameterList.AddVarchar( xParamTbl( 1, xParamIdx), 60)   'AspitID
            Call xParameterList.AddNumeric( xParamTbl( 2, xParamIdx), 8, 0) '企業CD
            Call xParameterList.AddNumeric( xParamTbl( 3, xParamIdx), 4, 0) '店舗CD
            Call xParameterList.AddNumeric( xParamTbl( 4, xParamIdx), 4, 0) '部門CD
            Call xParameterList.AddVarchar( xParamTbl( 5, xParamIdx), 10)   '納品日
            Call xParameterList.AddNumeric( xParamTbl( 6, xParamIdx), 4, 0) '指定科目CD
            Call xParameterList.AddVarchar( xParamTbl( 7, xParamIdx), 13)   '食材CD
            If Not ISNULL(xParamTbl( 8, xParamIdx)) Then
                Call xParameterList.AddVarchar(xParamTbl( 8, xParamIdx), 13)   '業者食材CD
            End If
            Call xParameterList.AddVarchar( xParamTbl( 9, xParamIdx), 50)   '食材名
            Call xParameterList.AddVarchar( xParamTbl(10, xParamIdx), 50)   '食材ｶﾅ名
            Call xParameterList.AddVarchar( xParamTbl(11, xParamIdx), 20)   '規格
            Call xParameterList.AddMoney(   xParamTbl(12, xParamIdx))       '入数
            Call xParameterList.AddMoney(   xParamTbl(13, xParamIdx))       '発注量制限数
            Call xParameterList.AddNumeric( xParamTbl(14, xParamIdx), 1, 0) '小数発注
            Call xParameterList.AddVarchar( xParamTbl(15, xParamIdx), 8)    '発注単位
            Call xParameterList.AddVarchar( xParamTbl(16, xParamIdx), 8)    '単価単位
            Call xParameterList.AddMoney(   xParamTbl(17, xParamIdx))       '発注単価
            Call xParameterList.AddMoney(   xParamTbl(18, xParamIdx))       '単価
            Call xParameterList.AddNumeric( xParamTbl(19, xParamIdx), 8, 0) '仕入先CD
            Call xParameterList.AddNumeric( xParamTbl(20, xParamIdx), 8, 0) '配送部門CD
            Call xParameterList.AddVarchar( xParamTbl(21, xParamIdx), 50)   '仕入先名
            Call xParameterList.AddNumeric( xParamTbl(22, xParamIdx), 3, 0) '営業所CD
            Call xParameterList.AddNumeric( xParamTbl(23, xParamIdx), 4, 0) '大分類CD
            Call xParameterList.AddVarchar( xParamTbl(24, xParamIdx), 50)   '大分類名
            Call xParameterList.AddNumeric( xParamTbl(25, xParamIdx), 4, 0) '科目CD
            Call xParameterList.AddNumeric( xParamTbl(26, xParamIdx), 4, 0) '中分類CD
            Call xParameterList.AddVarchar( xParamTbl(27, xParamIdx), 50)   '中分類名
            Call xParameterList.AddNumeric( xParamTbl(28, xParamIdx), 4, 0) '発注分類CD
            Call xParameterList.AddNumeric( xParamTbl(29, xParamIdx), 4, 0) '優先順位
            Call xParameterList.AddVarchar( xParamTbl(30, xParamIdx), 30)   '食材表示指定色
            Call xParameterList.AddNumeric( xParamTbl(31, xParamIdx), 4, 0) '配送ﾊﾟﾀｰﾝCD
            Call xParameterList.AddVarchar( xParamTbl(32, xParamIdx), 50)   '配送ﾊﾟﾀｰﾝ名称
            Call xParameterList.AddVarchar( xParamTbl(33, xParamIdx), 10)   '発注日
            Call xParameterList.AddNumeric( xParamTbl(34, xParamIdx), 1, 0) '更新ﾌﾗｸﾞ
            Call xParameterList.AddVarchar( xParamTbl(35, xParamIdx), 8)    'ﾕｰｻﾞID
            
            xParamIdx = xParamIdx + 1
            xParameterCount = xParameterCount + DIFF_COUNT
            
            If xParamIdx > Ubound(xParamTbl,2) Then
                'パラメータ追加終了
                If apblnConst_DebugMode Then
                    Call csOutputLogTxt(err.number, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp): xParameterCount＝" & xParameterCount, "Debug", apstrLogName)
                    Call csOutputLogTxt(err.number, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp): xParamIdx＝" & xParamIdx, "Debug", apstrLogName)
                End If
                Exit Do
            End If
        Loop
        
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", apstrLogName,apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        If xParamIdx > Ubound(xParamTbl,2) Then
            'ワークテーブルへの登録終了
            Exit Do
        End If
    Loop
    
    afInsertWH_HatchuNyuryokuKoshin2014 = True
End Function

Function afGetKakeritsu(ByRef rcurKakeritsu)
'************************************************************************
'*  関数名      : afGetKakeritsu
'*  機能概要    : 掛率の取得
'*  引数        : ByRef rcurKakeritsu 掛率(OUT)
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 14.12.24 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTemp
    Dim xTempTbl()
    Dim xTempCnt
    Dim xResultCode
    
    Dim xPrevWeekDayCount   '前週予測/予算日数
    Dim xPrevWeekKingaku    '前週予測売上額/予算金額
    Dim xThisWeekDayCount   '今週予測/予算日数
    Dim xThisWeekKingaku    '今週予測売上額/予算金額
    
    
    afGetKakeritsu = False
    
    Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax.asp", "afGetKakeritsu")
    
    '自動発注区分の取得
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "  [自動発注区分]"
    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetKakeritsu(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        'ﾛｸﾞの出力
        Call csOutputSqlLogError_Param("afGetKakeritsu(meisai_ajax.asp):SQL_DATA_NONE", xSql, xParameterList)
        apProcessingResult = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
	    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

	xParameterList.Clear()
	xSql = ""
    
    '掛率の算出
    Select Case cfTryCLng(xTemp, 0)
    Case P_CON_AUTO_HATCHU_FORECAST
        '自動発注区分が予測の場合
        ' SQL作成
        xSql = xSql & " SELECT"
        xSql = xSql & "  SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [対象日] >= ? AND [対象日] <= ? "
        xSql = xSql & "      THEN 1 "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 前週予測日数"
        xSql = xSql & "  , SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [対象日] >= ? AND [対象日] <= ? "
        xSql = xSql & "      THEN [予測売上額] "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 前週予測金額"
        xSql = xSql & "  , SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [対象日] >= ? AND [対象日] <= ? "
        xSql = xSql & "      THEN 1 "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 今週予測日数"
        xSql = xSql & "  , SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [対象日] >= ? AND [対象日] <= ? "
        xSql = xSql & "      THEN [予測売上額] "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 今週予測金額 "
        xSql = xSql & " FROM [H_日別売上予測F] WITH(NOLOCK)"
        xSql = xSql & " WHERE"
        xSql = xSql & "  [企業CD] = ? "
        xSql = xSql & "  AND [店舗CD] = ?"
        
    Case P_CON_AUTO_HATCHU_BUDGET
        '自動発注区分が予算の場合
        ' SQL作成
        xSql = xSql & " SELECT"
        xSql = xSql & "  SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [売上日] >= ? AND [売上日] <= ? "
        xSql = xSql & "      THEN 1 "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 前週予算日数"
        xSql = xSql & "  , SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [売上日] >= ? AND [売上日] <= ? "
        xSql = xSql & "      THEN [金額] "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 前週予算金額"
        xSql = xSql & "  , SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [売上日] >= ? AND [売上日] <= ? "
        xSql = xSql & "      THEN 1 "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 今週予算日数"
        xSql = xSql & "  , SUM( "
        xSql = xSql & "    CASE "
        xSql = xSql & "      WHEN [売上日] >= ? AND [売上日] <= ? "
        xSql = xSql & "      THEN [金額] "
        xSql = xSql & "      ELSE 0 "
        xSql = xSql & "      END"
        xSql = xSql & "  ) AS 今週予算金額 "
        xSql = xSql & " FROM [A_日別売上予算F] WITH(NOLOCK)"
        xSql = xSql & " WHERE"
        xSql = xSql & "  [企業CD] = ? "
        xSql = xSql & "  AND [店舗CD] = ?"
        
    Case Else
        'その他⇒掛率=1
        rcurKakeritsu = 1
        Set xParameterList = Nothing
        afGetKakeritsu = True
        Exit Function
    End Select
    
    'パラメータのセット
    Call xParameterList.AddVarchar(Format(DateAdd("d",-7,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '発注日-7日
    Call xParameterList.AddVarchar(Format(DateAdd("d",-1,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '発注日-1日
    Call xParameterList.AddVarchar(Format(DateAdd("d",-7,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '発注日-7日
    Call xParameterList.AddVarchar(Format(DateAdd("d",-1,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '発注日-1日
    Call xParameterList.AddVarchar(Format(Request("strHatchuSoteibi"),"yyyy/mm/dd"), 10)                    '発注日
    Call xParameterList.AddVarchar(Format(DateAdd("d",6,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)     '発注日+6日
    Call xParameterList.AddVarchar(Format(Request("strHatchuSoteibi"),"yyyy/mm/dd"), 10)                    '発注日
    Call xParameterList.AddVarchar(Format(DateAdd("d",6,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)     '発注日+6日
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                                               '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)                                             '店舗CD
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetKakeritsu(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    xPrevWeekDayCount = cfTryCLng(xTempTbl(0,0),0)
	    xPrevWeekKingaku  = cfTryCCur(xTempTbl(1,0),0)
	    xThisWeekDayCount = cfTryCLng(xTempTbl(2,0),0)
	    xThisWeekKingaku  = cfTryCCur(xTempTbl(3,0),0)
	    
	    If xPrevWeekDayCount = 7 And xThisWeekDayCount = 7 And xPrevWeekKingaku <> 0 Then
	        '前週予測(予算)日数 および 今週予測(予算)日数 が"7日" かつ 前週予測売上額(予算金額)<>0 の場合
	        '⇒掛率 = 今週予測売上額(予算金額) / 前週予測売上額(予算金額)
	        rcurKakeritsu = xThisWeekKingaku / xPrevWeekKingaku
	    Else
	        '上記以外⇒掛率=1
	        rcurKakeritsu = 1
	    End If
    Case SQL_DATA_NONE
	    '掛率=1
	    rcurKakeritsu = 1
    Case Else
        'SQL_NG
	    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing
    
    afGetKakeritsu = True

End Function

Function afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(ByVal vcurKakeritsu)
'************************************************************************
'*  関数名      : afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork
'*  機能概要    : WH_発注入力更新2014内の発注実績項目を更新する
'*  引数        : ByVal vcurKakeritsu 掛率(IN)
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 前週同曜日実績を自動表示する場合は掛率を考慮する
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.10.16 発注実績項目更新処理のレスポンスアップ修正 by 田坂
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.4.17  SQLエラーバグ対応 by 福岡
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.3.8   CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】1SQLのI/Oを減らすため前回発注日更新のSQLを分割 by 吉村
'*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.9.3   端数処理の修正 by 鈴木
'*              : Rev 23.11.7  V2A9-450 レスポンス向上対応 第2フェーズ（s-1208） by 阿部
'************************************************************************
    Dim xSql
    Dim xTempCnt
    Dim xIdx
    Dim xResultCode
    Dim xExistFurikaeFlg

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork")

    xSql = ""
    xSql = xSql & "UPDATE WH_発注入力更新2014  "
    xSql = xSql & "SET "
    xSql = xSql & "    WH_発注入力更新2014.ID             = CASE WHEN 発注締ﾌﾗｸﾞ = 0 THEN CONVERT(VARCHAR, WK_発注入力.ID) ELSE 'NEW' END "
    xSql = xSql & "    , WH_発注入力更新2014.検索時発注量 = ISNULL(WK_発注入力.発注未締数量, 0) "

    If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then
        '◆前週同曜日実績を自動表示する かつ 発注支援機能を使用しない場合のみ
        '※発注元量 = 0 かつ 発注締済量 = 0 の場合のみ前週値をｾｯﾄ(この段階では0をｾｯﾄ)
        '  上記以外の場合、自動表示しない場合と同じ取得値をｾｯﾄ
        xSql = xSql & "    , WH_発注入力更新2014.発注量       = CASE WHEN ISNULL(WK_発注入力.発注未締数量, 0) + ISNULL(WK_発注入力.発注締済数量, 0) = 0 "
        xSql = xSql & "                                              THEN 0"
        xSql = xSql & "                                              ELSE ISNULL(WK_発注入力.発注未締数量, 0) "
        xSql = xSql & "                                         END"
        xSql = xSql & "    , WH_発注入力更新2014.金額         = CASE WHEN ISNULL(WK_発注入力.発注未締数量, 0) + ISNULL(WK_発注入力.発注締済数量, 0) = 0"
        xSql = xSql & "                                              THEN 0"
        xSql = xSql & "                                              ELSE ROUND(ISNULL(WK_発注入力.発注未締数量, 0) * 入数 * 単価 + 0.49, 0)"
        xSql = xSql & "                                         END"
        xSql = xSql & "    , WH_発注入力更新2014.更新ﾌﾗｸﾞ     = CASE WHEN (ISNULL(WK_発注入力.発注未締数量, 0) + ISNULL(WK_発注入力.発注締済数量, 0) = 0) THEN 1 ELSE 0 END "
    Else
        '◆前週同曜日実績を自動表示しない もしくは 発注支援機能を使用する場合
        xSql = xSql & "    , WH_発注入力更新2014.発注量       = ISNULL(WK_発注入力.発注未締数量, 0) "
        xSql = xSql & "    , WH_発注入力更新2014.金額         = ROUND(ISNULL(WK_発注入力.発注未締数量, 0) * 入数 * 単価 + 0.49, 0)  "
    End If

    If apHatchuShimeZumiRyoHyojiFlag = True Or cfRequestToCLng("intZenBumonFlag",0) = 1 Then
        '発注締済量を表示する場合 又は 全部門選択時
        xSql = xSql & "    , WH_発注入力更新2014.発注締済量   = ISNULL(WK_発注入力.発注締済数量, 0) "
        xSql = xSql & "    , WH_発注入力更新2014.締済金額     = ROUND(ISNULL(WK_発注入力.発注締済数量, 0) * 入数 * 単価 + 0.49, 0)  "
    End If

    xSql = xSql & "FROM WH_発注入力更新2014  "

    '【発注量】
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 納品日 "
    xSql = xSql & "            , 科目CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & "            , 仕入先CD  "
    xSql = xSql & "            , 本部配送部門CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , SUM(CASE WHEN 発注締ﾌﾗｸﾞ = 0 THEN ID ELSE 0 END) AS ID "
    xSql = xSql & "            , SUM(CASE WHEN 発注締ﾌﾗｸﾞ = 0 THEN 発注数量 ELSE 0 END) AS 発注未締数量 "
    xSql = xSql & "            , SUM(CASE WHEN 発注締ﾌﾗｸﾞ = 1 THEN 発注数量 ELSE 0 END) AS 発注締済数量 "
    xSql = xSql & "            , MIN(発注締ﾌﾗｸﾞ) AS 発注締ﾌﾗｸﾞ"
    xSql = xSql & "        FROM H_発注F WITH(NOLOCK) "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 納品日 "
    xSql = xSql & "            , 科目CD "
    xSql = xSql & "            , 企業食材CD "
    xSql = xSql & "            , 仕入先CD  "
    xSql = xSql & "            , 本部配送部門CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "

    xSql = xSql & "    ) AS WK_発注入力  "
    xSql = xSql & "        ON WK_発注入力.企業CD = WH_発注入力更新2014.企業CD  "
    xSql = xSql & "        AND WK_発注入力.店舗CD = WH_発注入力更新2014.店舗CD  "
    xSql = xSql & "        AND WK_発注入力.部門CD = WH_発注入力更新2014.部門CD  "
    xSql = xSql & "        AND WK_発注入力.納品日 = WH_発注入力更新2014.納品日  "
    xSql = xSql & "        AND WK_発注入力.科目CD = CASE "
    xSql = xSql & "                                    WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD  "
    xSql = xSql & "                                    THEN 0  "
    xSql = xSql & "                                    ELSE WH_発注入力更新2014.指定科目CD  "
    xSql = xSql & "                                 END "
    xSql = xSql & "        AND WK_発注入力.企業食材CD = WH_発注入力更新2014.食材CD  "
    xSql = xSql & "        AND WK_発注入力.仕入先CD = WH_発注入力更新2014.仕入先CD  "
    xSql = xSql & "        AND WK_発注入力.本部配送部門CD = WH_発注入力更新2014.配送部門CD "
    xSql = xSql & "        AND WK_発注入力.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD  "

    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
    xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
    xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
    xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
    If Request("intZenBumonFlag") = 0 Then
        xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "
    End If

    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    If Request("intZenBumonFlag") = 0 Then
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    End If
	xSql = xSql & " OPTION(RECOMPILE) "

	Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear()

    
    If ((CLng(Request("intZenshuJissekiHyojiKubun")) = 1) And apintHatchuAmountPatternCD = 0) Or (apZenshuJissekiHyojiFlag = True) Then

        '仕入伝票分を更新
        xSql = ""
        xSql = xSql & "UPDATE WH_発注入力更新2014  "
        xSql = xSql & "SET "
        If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then
            xSql = xSql & "      WH_発注入力更新2014.発注量       = CASE WHEN 更新ﾌﾗｸﾞ = 1 "
            xSql = xSql & "                                              THEN ISNULL(WK_前週実績.前週実績, 0)"
            xSql = xSql & "                                              ELSE ISNULL(検索時発注量, 0) "
            xSql = xSql & "                                         END"
            If apZenshuJissekiHyojiFlag = True Then
                xSql = xSql & " ,"
            End If
        End If


        If apZenshuJissekiHyojiFlag = True Then
            '前週実績を表示する場合
            xSql = xSql & "    WH_発注入力更新2014.前週実績     = ISNULL(WK_前週実績.前週実績, 0)"
        End If


        xSql = xSql & " FROM WH_発注入力更新2014  "

        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              S_仕入伝票HF.企業CD "
        xSql = xSql & "            , S_仕入伝票HF.店舗CD "
        xSql = xSql & "            , S_仕入伝票HF.部門CD "
        xSql = xSql & "            , S_仕入伝票HF.科目CD  "
        xSql = xSql & "            , S_仕入伝票MF.企業食材CD  "
        xSql = xSql & "            , S_仕入伝票HF.仕入日 "
        xSql = xSql & "            , SUM(CASE WHEN 伝票区分 = 1 THEN - 仕入数量 ELSE 仕入数量 END) AS 前週実績  "
        xSql = xSql & "        FROM S_仕入伝票HF WITH(NOLOCK, INDEX([IDX_S_仕入伝票HF5])) "
        xSql = xSql & "            INNER LOOP JOIN S_仕入伝票MF WITH(NOLOCK, INDEX(PK_S_仕入伝票MF)) "
        xSql = xSql & "                ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD  "
        xSql = xSql & "                AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号  "
        xSql = xSql & "            WHERE "
        xSql = xSql & "                S_仕入伝票HF.伝票区分 <> 2  "
        xSql = xSql & "                AND S_仕入伝票HF.企業CD = ? "
        xSql = xSql & "                AND S_仕入伝票HF.店舗CD = ? "
        xSql = xSql & "                AND S_仕入伝票HF.部門CD = ? "
        xSql = xSql & "                AND 仕入日 >= ? "
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                                               '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)                                             '店舗CD
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)                                             '部門CD
        Call xParameterList.AddVarchar(Format(DateAdd("d",-7,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '仕入日
        xSql = xSql & "        GROUP BY "
        xSql = xSql & "            S_仕入伝票HF.企業CD "
        xSql = xSql & "            , S_仕入伝票HF.店舗CD "
        xSql = xSql & "            , S_仕入伝票HF.部門CD "
        xSql = xSql & "            , S_仕入伝票HF.科目CD  "
        xSql = xSql & "            , S_仕入伝票MF.企業食材CD  "
        xSql = xSql & "            , S_仕入伝票HF.仕入日  "
        xSql = xSql & "    ) AS WK_前週実績  "
        xSql = xSql & "        ON WK_前週実績.企業CD = WH_発注入力更新2014.企業CD  "
        xSql = xSql & "        AND WK_前週実績.店舗CD = WH_発注入力更新2014.店舗CD  "
        xSql = xSql & "        AND WK_前週実績.部門CD = WH_発注入力更新2014.部門CD  "
        xSql = xSql & "        AND WK_前週実績.科目CD = CASE "
        xSql = xSql & "                                     WHEN WH_発注入力更新2014.指定科目CD = 0  "
        xSql = xSql & "                                     THEN WH_発注入力更新2014.科目CD  "
        xSql = xSql & "                                     ELSE WH_発注入力更新2014.指定科目CD  "
        xSql = xSql & "                                 END "
        xSql = xSql & "        AND WK_前週実績.企業食材CD = WH_発注入力更新2014.食材CD  "
        xSql = xSql & "        AND WK_前週実績.仕入日 = DATEADD(DAY,-7,WH_発注入力更新2014.納品日) "

        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
        If Request("intZenBumonFlag") = 0 Then
            xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "
        End If

        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        If Request("intZenBumonFlag") = 0 Then
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
        End If
	    xSql = xSql & " OPTION(RECOMPILE) "

	    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
		    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If


        xParameterList.Clear()

        'G_振替Fﾁｪｯｸ
        If Not afCheckFurikaeFile(xExistFurikaeFlg) Then
            Set xParameterList = Nothing
            Exit Function
        End If
        
        If xExistFurikaeFlg Then
            '振替伝票分を更新
            xSql = ""
            xSql = xSql & "UPDATE WH_発注入力更新2014  "
            xSql = xSql & "SET "
            If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then
                xSql = xSql & "      WH_発注入力更新2014.発注量       = CASE WHEN 更新ﾌﾗｸﾞ = 1 "
                xSql = xSql & "                                              THEN 発注量 + ISNULL(WK_前週実績.前週実績, 0)"
                xSql = xSql & "                                              ELSE ISNULL(検索時発注量, 0) "
                xSql = xSql & "                                         END"
                If apZenshuJissekiHyojiFlag = True Then
                    xSql = xSql & " ,"
                End If
            End If


            If apZenshuJissekiHyojiFlag = True Then
                '前週実績を表示する場合
                xSql = xSql & "    WH_発注入力更新2014.前週実績     = WH_発注入力更新2014.前週実績 + ISNULL(WK_前週実績.前週実績, 0)"
            End If

            xSql = xSql & " FROM WH_発注入力更新2014  "

            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              WK_振替実績.企業CD "
            xSql = xSql & "            , WK_振替実績.店舗CD "
            xSql = xSql & "            , WK_振替実績.部門CD "
            xSql = xSql & "            , WK_振替実績.科目CD  "
            xSql = xSql & "            , WK_振替実績.企業食材CD  "
            xSql = xSql & "            , WK_振替実績.振替日 "
            xSql = xSql & "            , SUM(WK_振替実績.数量) AS 前週実績 "
            xSql = xSql & "        FROM (  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      G_振替F.企業CD "
            xSql = xSql & "                    , G_振替F.振替先店舗CD AS 店舗CD "
            xSql = xSql & "                    , G_振替F.振替先部門CD AS 部門CD "
            xSql = xSql & "                    , G_振替F.科目CD  "
            xSql = xSql & "                    , G_振替F.企業食材CD  "
            xSql = xSql & "                    , G_振替F.振替日 "
            xSql = xSql & "                    , SUM(振替数量)        AS 数量  "
            xSql = xSql & "                FROM G_振替F WITH(NOLOCK) "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    G_振替F.企業CD = ? "
            xSql = xSql & "                    AND G_振替F.振替先店舗CD = ? "
            xSql = xSql & "                    AND G_振替F.振替先部門CD = ? "
            xSql = xSql & "                    AND 振替日 >= ? "
            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                                               '企業CD
            Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)                                             '店舗CD
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)                                             '部門CD
            Call xParameterList.AddVarchar(Format(DateAdd("d",-7,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '振替日
            xSql = xSql & "                GROUP BY "
            xSql = xSql & "                    G_振替F.企業CD "
            xSql = xSql & "                    , G_振替F.振替先店舗CD "
            xSql = xSql & "                    , G_振替F.振替先部門CD "
            xSql = xSql & "                    , G_振替F.科目CD  "
            xSql = xSql & "                    , G_振替F.企業食材CD  "
            xSql = xSql & "                    , G_振替F.振替日  "
            xSql = xSql & "            ) AS WK_振替実績 "

            xSql = xSql & "        GROUP BY "
            xSql = xSql & "            WK_振替実績.企業CD "
            xSql = xSql & "            , WK_振替実績.店舗CD "
            xSql = xSql & "            , WK_振替実績.部門CD "
            xSql = xSql & "            , WK_振替実績.科目CD "
            xSql = xSql & "            , WK_振替実績.企業食材CD "
            xSql = xSql & "            , WK_振替実績.振替日 "

            xSql = xSql & "    ) AS WK_前週実績  "
            xSql = xSql & "        ON WK_前週実績.企業CD = WH_発注入力更新2014.企業CD  "
            xSql = xSql & "        AND WK_前週実績.店舗CD = WH_発注入力更新2014.店舗CD  "
            xSql = xSql & "        AND WK_前週実績.部門CD = WH_発注入力更新2014.部門CD  "
            xSql = xSql & "        AND WK_前週実績.科目CD = CASE "
            xSql = xSql & "                                     WHEN WH_発注入力更新2014.指定科目CD = 0  "
            xSql = xSql & "                                     THEN WH_発注入力更新2014.科目CD  "
            xSql = xSql & "                                     ELSE WH_発注入力更新2014.指定科目CD  "
            xSql = xSql & "                                 END "
            xSql = xSql & "        AND WK_前週実績.企業食材CD = WH_発注入力更新2014.食材CD  "
            xSql = xSql & "        AND WK_前週実績.振替日 = DATEADD(DAY,-7,WH_発注入力更新2014.納品日) "

            xSql = xSql & "WHERE "
            xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
            xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
            xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
            xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
            If Request("intZenBumonFlag") = 0 Then
                xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "
            End If

            Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
            Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
            If Request("intZenBumonFlag") = 0 Then
                Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
            End If
	        xSql = xSql & " OPTION(RECOMPILE) "

	        Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)

            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
		        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function
            End If


            xParameterList.Clear()


    
            xSql = ""
            xSql = xSql & "UPDATE WH_発注入力更新2014  "
            xSql = xSql & "SET "
            If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then
                xSql = xSql & "      WH_発注入力更新2014.発注量       = CASE WHEN 更新ﾌﾗｸﾞ = 1 "
                xSql = xSql & "                                              THEN 発注量 + ISNULL(WK_前週実績.前週実績, 0)"
                xSql = xSql & "                                              ELSE ISNULL(検索時発注量, 0) "
                xSql = xSql & "                                         END"
                If apZenshuJissekiHyojiFlag = True Then
                    xSql = xSql & " ,"
                End If
            End If


            If apZenshuJissekiHyojiFlag = True Then
                '前週実績を表示する場合
                xSql = xSql & "    WH_発注入力更新2014.前週実績     = WH_発注入力更新2014.前週実績 + ISNULL(WK_前週実績.前週実績, 0)"
            End If

            xSql = xSql & " FROM WH_発注入力更新2014  "

            xSql = xSql & "    LEFT JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              WK_振替実績.企業CD "
            xSql = xSql & "            , WK_振替実績.店舗CD "
            xSql = xSql & "            , WK_振替実績.部門CD "
            xSql = xSql & "            , WK_振替実績.科目CD  "
            xSql = xSql & "            , WK_振替実績.企業食材CD  "
            xSql = xSql & "            , WK_振替実績.振替日 "
            xSql = xSql & "            , SUM(WK_振替実績.数量) AS 前週実績 "
            xSql = xSql & "        FROM (  "
            xSql = xSql & "                SELECT "
            xSql = xSql & "                      G_振替F.企業CD "
            xSql = xSql & "                    , G_振替F.振替元店舗CD AS 店舗CD "
            xSql = xSql & "                    , G_振替F.振替元部門CD AS 部門CD "
            xSql = xSql & "                    , G_振替F.科目CD  "
            xSql = xSql & "                    , G_振替F.企業食材CD  "
            xSql = xSql & "                    , G_振替F.振替日 "
            xSql = xSql & "                    , - SUM(振替数量)        AS 数量  "
            xSql = xSql & "                FROM G_振替F WITH(NOLOCK) "
            xSql = xSql & "                WHERE "
            xSql = xSql & "                    G_振替F.企業CD = ? "
            xSql = xSql & "                    AND G_振替F.振替元店舗CD = ? "
            xSql = xSql & "                    AND G_振替F.振替元部門CD = ? "
            xSql = xSql & "                    AND 振替日 >= ? "
            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                                               '企業CD
            Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)                                             '店舗CD
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)                                             '部門CD
            Call xParameterList.AddVarchar(Format(DateAdd("d",-7,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '振替日
            xSql = xSql & "                GROUP BY "
            xSql = xSql & "                    G_振替F.企業CD "
            xSql = xSql & "                    , G_振替F.振替元店舗CD "
            xSql = xSql & "                    , G_振替F.振替元部門CD "
            xSql = xSql & "                    , G_振替F.科目CD  "
            xSql = xSql & "                    , G_振替F.企業食材CD  "
            xSql = xSql & "                    , G_振替F.振替日  "
            xSql = xSql & "            ) AS WK_振替実績 "

            xSql = xSql & "        GROUP BY "
            xSql = xSql & "            WK_振替実績.企業CD "
            xSql = xSql & "            , WK_振替実績.店舗CD "
            xSql = xSql & "            , WK_振替実績.部門CD "
            xSql = xSql & "            , WK_振替実績.科目CD "
            xSql = xSql & "            , WK_振替実績.企業食材CD "
            xSql = xSql & "            , WK_振替実績.振替日 "

            xSql = xSql & "    ) AS WK_前週実績  "
            xSql = xSql & "        ON WK_前週実績.企業CD = WH_発注入力更新2014.企業CD  "
            xSql = xSql & "        AND WK_前週実績.店舗CD = WH_発注入力更新2014.店舗CD  "
            xSql = xSql & "        AND WK_前週実績.部門CD = WH_発注入力更新2014.部門CD  "
            xSql = xSql & "        AND WK_前週実績.科目CD = CASE "
            xSql = xSql & "                                     WHEN WH_発注入力更新2014.指定科目CD = 0  "
            xSql = xSql & "                                     THEN WH_発注入力更新2014.科目CD  "
            xSql = xSql & "                                     ELSE WH_発注入力更新2014.指定科目CD  "
            xSql = xSql & "                                 END "
            xSql = xSql & "        AND WK_前週実績.企業食材CD = WH_発注入力更新2014.食材CD  "
            xSql = xSql & "        AND WK_前週実績.振替日 = DATEADD(DAY,-7,WH_発注入力更新2014.納品日) "

            xSql = xSql & "WHERE "
            xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
            xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
            xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
            xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
            If Request("intZenBumonFlag") = 0 Then
                xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "
            End If

            Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
            Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
            If Request("intZenBumonFlag") = 0 Then
                Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
            End If
	        xSql = xSql & " OPTION(RECOMPILE) "

	        Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)

            xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
            If xResultCode <> SQL_SUCCESS Then
		        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                Set xParameterList = Nothing
                Exit Function
            End If        

        End If

        xParameterList.Clear()
        
        '発注量、金額、前週実績更新

        xSql = ""
        xSql = xSql & "UPDATE WH_発注入力更新2014  "
        xSql = xSql & "SET "

        If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then
            '◆前週同曜日実績を自動表示する かつ 発注支援機能を使用しない場合のみ
            '※発注元量 = 0 かつ 発注締済量 = 0 の場合のみ前週値をｾｯﾄ
            '  上記以外の場合、自動表示しない場合と同じ取得値をｾｯﾄ
            xSql = xSql & "      WH_発注入力更新2014.発注量       = CASE WHEN 更新ﾌﾗｸﾞ = 1 "
            xSql = xSql & "                                              THEN CASE WHEN ISNULL(入数,0)=0 THEN 0 ELSE ROUND(ROUND(ISNULL(発注量, 0) / 入数 + 0.49, 0) * ?, 0) END"
            xSql = xSql & "                                              ELSE ISNULL(検索時発注量, 0) "
            xSql = xSql & "                                         END"
            xSql = xSql & "    , WH_発注入力更新2014.金額         = CASE WHEN 更新ﾌﾗｸﾞ = 1"
            xSql = xSql & "                                              THEN CASE WHEN ISNULL(入数,0)=0 THEN 0 ELSE ROUND(ROUND(ROUND(ISNULL(発注量, 0) / 入数 + 0.49, 0) * ?, 0) * 入数 * 単価 + 0.49, 0) END"
            xSql = xSql & "                                              ELSE ROUND(ISNULL(検索時発注量, 0) * 入数 * 単価 + 0.49, 0)"
            xSql = xSql & "                                         END"
            Call xParameterList.AddMoney(vcurKakeritsu)     '掛率
            Call xParameterList.AddMoney(vcurKakeritsu)     '掛率
            xSql = xSql & "    , WH_発注入力更新2014.更新ﾌﾗｸﾞ     = CASE WHEN WH_発注入力更新2014.更新ﾌﾗｸﾞ = 1 AND (ISNULL(発注量 , 0) > 0) THEN 1 ELSE 0 END " '※検索時発注量 <> 発注量 の場合、"1" をセット
            If apZenshuJissekiHyojiFlag = True Then
                xSql = xSql & " ,"
            End If
        End If

        If apZenshuJissekiHyojiFlag = True Then
            '前週実績を表示する場合
            xSql = xSql & "    WH_発注入力更新2014.前週実績     = CASE WHEN ISNULL(入数,0)=0 THEN 0 ELSE ISNULL(WH_発注入力更新2014.前週実績 / 入数, 0) END "
        End If

        xSql = xSql & " FROM WH_発注入力更新2014  "

        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
        If Request("intZenBumonFlag") = 0 Then
            xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "
        End If

        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        If Request("intZenBumonFlag") = 0 Then
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
        End If
	    xSql = xSql & " OPTION(RECOMPILE) "

	    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
		    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If
    End If

    xParameterList.Clear()

    '前回発注量更新(前回発注日 又は 前回実績 を表示する場合のみ)
    If (apZenkaiHatchuBiHyojiFlag = True) Or (apZenkaiHatchuRyoHyojiFlag = True) Then
        
       'SQL構築（H_発注Fをワークに投入）
        xSql = ""
        xSql = xSql & "INSERT INTO WH_発注F_前回発注( "
        xSql = xSql & "      作成日時,"
        xSql = xSql & "      AspitID,"
        xSql = xSql & "      企業CD,"
        xSql = xSql & "      店舗CD,"
        xSql = xSql & "      部門CD,"
        xSql = xSql & "      仕入先CD,"
        xSql = xSql & "      本部配送部門CD,"
        xSql = xSql & "      発注日,"
        xSql = xSql & "      納品日,"
        xSql = xSql & "      科目CD,"
        xSql = xSql & "      企業食材CD,"
        xSql = xSql & "      発注数量,"
        xSql = xSql & "      配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "      ) "
        xSql = xSql & "SELECT" 
        xSql = xSql & "      ? AS 作成日時, "
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19) '作成日時:Varchar(19)
        xSql = xSql & "      ? AS AspitID, "
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        xSql = xSql & "      企業CD,"
        xSql = xSql & "      店舗CD,"
        xSql = xSql & "      部門CD,"
        xSql = xSql & "      仕入先CD,"
        xSql = xSql & "      本部配送部門CD,"
        xSql = xSql & "      発注日,"
        xSql = xSql & "      納品日,"
        xSql = xSql & "      科目CD,"
        xSql = xSql & "      企業食材CD,"
        xSql = xSql & "      SUM(発注数量),"
        xSql = xSql & "      配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & " FROM H_発注F WITH(INDEX(IDX_H_発注F1)) "
        xSql = xSql & "WHERE "
        xSql = xSql & "      H_発注F.企業CD = ? "
        xSql = xSql & "  AND H_発注F.店舗CD = ? "
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        If Request("intZenBumonFlag") = 0 Then
            xSql = xSql & "    AND H_発注F.部門CD = ? "
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)     '部門CD
        End If
        xSql = xSql & "  AND H_発注F.発注締ﾌﾗｸﾞ = 1 "
        xSql = xSql & "  AND EXISTS("
        xSql = xSql & "      SELECT * FROM WH_発注入力更新2014"
        xSql = xSql & "       WHERE 作成日時 = ? " 
        xSql = xSql & "         AND AspitID  = ? "
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        xSql = xSql & "         AND H_発注F.企業CD=WH_発注入力更新2014.企業CD"
        xSql = xSql & "         AND H_発注F.店舗CD=WH_発注入力更新2014.店舗CD"
        xSql = xSql & "         AND H_発注F.部門CD=WH_発注入力更新2014.部門CD"
        xSql = xSql & "         AND H_発注F.科目CD = CASE WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD THEN 0 ELSE WH_発注入力更新2014.指定科目CD END"
        xSql = xSql & "         AND H_発注F.企業食材CD = WH_発注入力更新2014.食材CD"
        xSql = xSql & "         AND H_発注F.本部配送部門CD = WH_発注入力更新2014.配送部門CD"
        xSql = xSql & "         AND H_発注F.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD"

        '過去の発注の中で発注日が最新のもののみ抽出
        xSql = xSql & "         AND H_発注F.発注日 = "
        xSql = xSql & "             (SELECT MAX(発注日) FROM H_発注F WITH(INDEX(IDX_H_発注F1))"
        xSql = xSql & "              WHERE H_発注F.企業CD = WH_発注入力更新2014.企業CD"
        xSql = xSql & "                AND H_発注F.店舗CD = WH_発注入力更新2014.店舗CD"
        xSql = xSql & "                AND H_発注F.部門CD = WH_発注入力更新2014.部門CD"
        xSql = xSql & "                AND H_発注F.科目CD = CASE WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD THEN 0 ELSE WH_発注入力更新2014.指定科目CD END"
        xSql = xSql & "                AND H_発注F.企業食材CD = WH_発注入力更新2014.食材CD"
        xSql = xSql & "                AND H_発注F.本部配送部門CD = WH_発注入力更新2014.配送部門CD"
        xSql = xSql & "                AND H_発注F.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "                AND H_発注F.発注締ﾌﾗｸﾞ = 1"
        xSql = xSql & "             )"

        xSql = xSql & "         )"
        xSql = xSql & "    GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "        ,店舗CD"
        xSql = xSql & "        ,部門CD"
        xSql = xSql & "        ,納品日"
        xSql = xSql & "        ,科目CD"
        xSql = xSql & "        ,企業食材CD"
        xSql = xSql & "        ,仕入先CD"
        xSql = xSql & "        ,本部配送部門CD"
        xSql = xSql & "        ,配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "        ,発注日"
        xSql = xSql & " OPTION(RECOMPILE) "
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)
        
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If 
       xParameterList.Clear()   
 
        'SQL構築（まず前回発注日を更新）
        xSql = ""
        xSql = xSql & "UPDATE WH_発注入力更新2014  "
        xSql = xSql & "SET "
        xSql = xSql & " WH_発注入力更新2014.前回発注日 = 前回発注.前回発注日"
        xSql = xSql & " FROM WH_発注入力更新2014"
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "    SELECT"
        xSql = xSql & "         企業CD"
        xSql = xSql & "        ,店舗CD"
        xSql = xSql & "        ,部門CD"
        xSql = xSql & "        ,科目CD"
        xSql = xSql & "        ,企業食材CD"
        xSql = xSql & "        ,仕入先CD"
        xSql = xSql & "        ,本部配送部門CD"
        xSql = xSql & "        ,配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & "        ,MAX(発注日) AS 前回発注日"
        xSql = xSql & "    FROM WH_発注F_前回発注 WITH(NOLOCK)"
        xSql = xSql & "   WHERE 作成日時= ? " 
        xSql = xSql & "     AND AspitID = ? "
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        xSql = xSql & "    GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "        ,店舗CD"
        xSql = xSql & "        ,部門CD"
        xSql = xSql & "        ,科目CD"
        xSql = xSql & "        ,企業食材CD"
        xSql = xSql & "        ,仕入先CD"
        xSql = xSql & "        ,本部配送部門CD"
        xSql = xSql & "        ,配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & ") AS 前回発注"
        xSql = xSql & "  ON 前回発注.企業CD = WH_発注入力更新2014.企業CD"
        xSql = xSql & " AND 前回発注.店舗CD = WH_発注入力更新2014.店舗CD"
        xSql = xSql & " AND 前回発注.部門CD = WH_発注入力更新2014.部門CD"
        xSql = xSql & " AND 前回発注.科目CD = CASE WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD THEN 0 ELSE WH_発注入力更新2014.指定科目CD END"
        xSql = xSql & " AND 前回発注.企業食材CD = WH_発注入力更新2014.食材CD"
        xSql = xSql & " AND 前回発注.仕入先CD = WH_発注入力更新2014.仕入先CD"
        xSql = xSql & " AND 前回発注.本部配送部門CD = WH_発注入力更新2014.配送部門CD"
        xSql = xSql & " AND 前回発注.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD"
        xSql = xSql & " WHERE"
        xSql = xSql & "     WH_発注入力更新2014.作成日時 = ?"
        xSql = xSql & " AND WH_発注入力更新2014.AspitID = ?"
        xSql = xSql & " AND WH_発注入力更新2014.企業CD = ?"
        xSql = xSql & " AND WH_発注入力更新2014.店舗CD = ?"
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        If Request("intZenBumonFlag") = 0 Then
            xSql = xSql & " AND WH_発注入力更新2014.部門CD = ? "
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)     '部門CD
        End If
        xSql = xSql & " OPTION(RECOMPILE) "
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)
        
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If     
        
        xParameterList.Clear()
        'SQL構築（次に前回実績を更新）
        xSql = ""
        xSql = xSql & "UPDATE WH_発注入力更新2014  "
        xSql = xSql & "SET "
        xSql = xSql & "    WH_発注入力更新2014.前回実績     = ISNULL(WK_前回発注量.前回発注数量, 0) "
        xSql = xSql & " FROM WH_発注入力更新2014  "
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              企業CD "
        xSql = xSql & "            , 店舗CD "
        xSql = xSql & "            , 部門CD "
        xSql = xSql & "            , 科目CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & "            , 仕入先CD "
        xSql = xSql & "            , 本部配送部門CD "
        xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "            , 発注日        AS 前回発注日 "
        xSql = xSql & "            , SUM(発注数量) AS 前回発注数量  "
        xSql = xSql & "         FROM WH_発注F_前回発注 WITH(NOLOCK)"
        xSql = xSql & "        WHERE 作成日時= ? " 
        xSql = xSql & "          AND AspitID = ? "
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)

        xSql = xSql & "        GROUP BY "
        xSql = xSql & "            企業CD "
        xSql = xSql & "            , 店舗CD "
        xSql = xSql & "            , 部門CD "
        xSql = xSql & "            , 科目CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & "            , 仕入先CD "
        xSql = xSql & "            , 本部配送部門CD "
        xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "
         xSql = xSql & "           , 発注日 "
        xSql = xSql & "    ) AS WK_前回発注量  "
        xSql = xSql & "        ON WK_前回発注量.企業CD = WH_発注入力更新2014.企業CD  "
        xSql = xSql & "        AND WK_前回発注量.店舗CD = WH_発注入力更新2014.店舗CD  "
        xSql = xSql & "        AND WK_前回発注量.部門CD = WH_発注入力更新2014.部門CD  "
        xSql = xSql & "        AND WK_前回発注量.科目CD = CASE "
        xSql = xSql & "                                      WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD  "
        xSql = xSql & "                                      THEN 0  "
        xSql = xSql & "                                      ELSE WH_発注入力更新2014.指定科目CD  "
        xSql = xSql & "                                   END "
        xSql = xSql & "        AND WK_前回発注量.企業食材CD = WH_発注入力更新2014.食材CD  "
        xSql = xSql & "        AND WK_前回発注量.仕入先CD = WH_発注入力更新2014.仕入先CD  "
        xSql = xSql & "        AND WK_前回発注量.本部配送部門CD = WH_発注入力更新2014.配送部門CD  "
        xSql = xSql & "        AND WK_前回発注量.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "        AND WK_前回発注量.前回発注日 = WH_発注入力更新2014.前回発注日 "

        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
        If Request("intZenBumonFlag") = 0 Then
            xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "
        End If

        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        If Request("intZenBumonFlag") = 0 Then
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)     '部門CD
        End If
	    xSql = xSql & " OPTION(RECOMPILE) "

	    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
		    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If
    End If

    xParameterList.Clear()

    '摘要更新(適用を表示する場合のみ)
    If apTekiyo_DisplayFlag = True Then
        xSql = ""
        xSql = xSql & "UPDATE WH_発注入力更新2014  "
        xSql = xSql & "SET "

        xSql = xSql & "    WH_発注入力更新2014.摘要区分     = ISNULL(WK_摘要管理.摘要区分, 0) "
        xSql = xSql & "    , WH_発注入力更新2014.摘要CD       = ISNULL(WK_摘要.摘要CD, 0)  "
        xSql = xSql & "    , WH_発注入力更新2014.摘要文言     = ISNULL(WK_摘要.摘要文言, '')  "

        xSql = xSql & " FROM WH_発注入力更新2014  "

        '【適用区分】
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              企業CD "
        xSql = xSql & "            , 仕入先CD "
        xSql = xSql & "            , 摘要区分 "
        xSql = xSql & "        FROM M_摘要管理 WITH(NOLOCK) "
        xSql = xSql & "    ) AS WK_摘要管理  "
        xSql = xSql & "        ON WK_摘要管理.企業CD = WH_発注入力更新2014.企業CD  "
        xSql = xSql & "        AND WK_摘要管理.仕入先CD = WH_発注入力更新2014.仕入先CD  "

        '【適用】
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              H_発注F.企業CD "
        xSql = xSql & "            , H_発注F.店舗CD "
        xSql = xSql & "            , H_発注F.部門CD "
        xSql = xSql & "            , H_発注F.納品日 "
        xSql = xSql & "            , H_発注F.科目CD "
        xSql = xSql & "            , H_発注F.企業食材CD "
        xSql = xSql & "            , H_発注F.仕入先CD "
        xSql = xSql & "            , H_発注F.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "            , H_発注F.発注締ﾌﾗｸﾞ "
        xSql = xSql & "            , H_発注F.摘要CD "
        xSql = xSql & "            , H_発注F.摘要文言 "
        xSql = xSql & "        FROM H_発注F WITH(NOLOCK) "
        xSql = xSql & "            LEFT JOIN M_摘要名称 WITH(NOLOCK) "
        xSql = xSql & "                ON M_摘要名称.企業CD = H_発注F.企業CD  "
        xSql = xSql & "                AND M_摘要名称.仕入先CD = H_発注F.仕入先CD  "
        xSql = xSql & "                AND M_摘要名称.摘要CD = H_発注F.摘要CD "
        xSql = xSql & "    ) AS WK_摘要 "
        xSql = xSql & "        ON WK_摘要.企業CD = WH_発注入力更新2014.企業CD  "
        xSql = xSql & "        AND WK_摘要.店舗CD = WH_発注入力更新2014.店舗CD  "
        xSql = xSql & "        AND WK_摘要.部門CD = WH_発注入力更新2014.部門CD  "
        xSql = xSql & "        AND WK_摘要.納品日 = WH_発注入力更新2014.納品日  "
        xSql = xSql & "        AND WK_摘要.科目CD = WH_発注入力更新2014.指定科目CD  "
        xSql = xSql & "        AND WK_摘要.科目CD = CASE "
        xSql = xSql & "                                WHEN WH_発注入力更新2014.指定科目CD = WH_発注入力更新2014.科目CD  "
        xSql = xSql & "                                THEN 0  "
        xSql = xSql & "                                ELSE WH_発注入力更新2014.指定科目CD  "
        xSql = xSql & "                             END "
        xSql = xSql & "        AND WK_摘要.企業食材CD = WH_発注入力更新2014.食材CD  "
        xSql = xSql & "        AND WK_摘要.仕入先CD = WH_発注入力更新2014.仕入先CD  "
        xSql = xSql & "        AND WK_摘要.配送ﾊﾟﾀｰﾝCD = WH_発注入力更新2014.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "        AND WK_摘要.発注締ﾌﾗｸﾞ = 0 "

        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_発注入力更新2014.作成日時 = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.AspitID = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.企業CD = ? "
        xSql = xSql & "    AND WH_発注入力更新2014.店舗CD = ? "
        If Request("intZenBumonFlag") = 0 Then
            xSql = xSql & "    AND WH_発注入力更新2014.部門CD = ? "
        End If

        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        If Request("intZenBumonFlag") = 0 Then
            Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
        End If
	    xSql = xSql & " OPTION(RECOMPILE) "

	    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork", xSql, xParameterList)

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
		    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If

    End If

    Set xParameterList = Nothing
    afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork = True

End Function

Function afUpdateHatchuSupportColumn()
'************************************************************************
'*  関数名      : afUpdateHatchuSupportColumn
'*  機能概要    : WH_発注入力更新2014内の発注支援項目を更新する
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 14.12.24 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 19.6.18  No.19_007 イートアンド新受発注対応 by 松尾
'*              : Rev 21.8.5   No.253 SESSIONID削除 AspitID追加 by 横尾  
'*              : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'*              : Rev 25.1.20   V2A9-1183 発注入力（発注支援）検索エラーレスポンス対応 (help-13160) by tamura
'************************************************************************
    Dim xSql
    Dim xTempCnt
    Dim xIdx
    Dim xResultCode
    Dim xCalculateColName_1
    Dim xCalculateColName_2
    Dim xCalculateSqlParts
    Dim xHatchuSoteibi
    xHatchuSoteibi = cfFormatDateYMD(Request("strHatchuSoteibi"))

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax.asp", "afUpdateHatchuSupportColumn")

    '【1.発注支援関連項目の更新】
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] "
    xSql = xSql & "SET"
    '自動計算分
    xCalculateColName_1 = cfIIf(apintHatchuSupportCalculateKubun = 1, "wk_自動計算.[理論在庫数_発注要否判定用]", "wk_自動計算.[棚卸数]")
    xCalculateColName_2 = cfIIf(apintHatchuSupportCalculateKubun = 1, "wk_自動計算.[理論在庫数_発注数計算用]", "wk_自動計算.[棚卸数]")
    xSql = xSql & "   [WH_発注入力更新2014].[自動計算分] = CASE "
    xSql = xSql & "    WHEN Wk_自動計算.[発注点] >= " & xCalculateColName_1 & " "
    xSql = xSql & "    THEN CASE WHEN Wk_自動計算.[発注支援計算方法] = 3 Or Wk_自動計算.[発注支援計算方法] = 6 "
    xSql = xSql & "              THEN Wk_自動計算.[適正在庫数] - " & xCalculateColName_2 & " "
    xSql = xSql & "              WHEN Wk_自動計算.[発注支援計算方法] = 4 "
    xSql = xSql & "              THEN Wk_自動計算.[定量数] "
    xSql = xSql & "              ELSE 0 "
    xSql = xSql & "              END"
    xSql = xSql & "    ELSE 0"
    xSql = xSql & "    END "
    '在庫数
    xSql = xSql & "  ,[WH_発注入力更新2014].[在庫数] = Wk_自動計算.[棚卸数] "
    '発注方法
    xSql = xSql & "  ,[WH_発注入力更新2014].[発注方法] = CASE "
    xSql = xSql & "    WHEN Wk_自動計算.[発注支援計算方法] = 3 "
    xSql = xSql & "    THEN '適正(発注点)' "
    xSql = xSql & "    WHEN Wk_自動計算.[発注支援計算方法] = 4 "
    xSql = xSql & "    THEN '定量(発注点)' "
    xSql = xSql & "    WHEN Wk_自動計算.[発注支援計算方法] = 6 "
    xSql = xSql & "    THEN '発注点=適正在庫' "
    xSql = xSql & "    ELSE '' "
    xSql = xSql & "    END"
    '発注点
    xSql = xSql & "  ,[WH_発注入力更新2014].[発注点] = Wk_自動計算.[発注点] "
    '適正在庫
    xSql = xSql & "  ,[WH_発注入力更新2014].[適正在庫] = Wk_自動計算.[適正在庫数] "
    '定量数
    xSql = xSql & "  ,[WH_発注入力更新2014].[定量数] = Wk_自動計算.[定量数] "
    '発注当日理論在庫
    xSql = xSql & "  ,[WH_発注入力更新2014].[発注当日理論在庫] = wk_自動計算.[理論在庫数_発注要否判定用] "
    
    xSql = xSql & "FROM [WH_発注入力更新2014] "
    '===Wk_自動計算===
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "      TMP_発注入力.[食材CD]"
    xSql = xSql & "      , TMP_発注入力.[納品日]"
    If apintHatchuSupportCompositeKubun = 1 Then
        '[M_発注ｺﾝﾄﾛｰﾙ].[発注支援複合設定区分] = 1 の場合、店舗設定、業態設定の両方を参照
        xSql = xSql & "      , IsNull(TMP_店舗_食材管理設定.[発注支援計算方法] , IsNull(TMP_業態_食材管理設定.[発注支援計算方法] , 0)) AS 発注支援計算方法"
        xSql = xSql & "      , IsNull(TMP_店舗_食材管理設定.[発注点]           , IsNull(TMP_業態_食材管理設定.[発注点]           , 0)) AS 発注点"
        xSql = xSql & "      , IsNull(TMP_店舗_食材管理設定.[適正在庫数]       , IsNull(TMP_業態_食材管理設定.[適正在庫数]       , 0)) AS 適正在庫数"
        xSql = xSql & "      , IsNull(TMP_店舗_食材管理設定.[発注定量_単価単位], IsNull(TMP_業態_食材管理設定.[発注定量_単価単位], 0)) AS 定量数"
    Else
        '上記以外の場合、店舗設定、または業態設定のどちらかを参照
        xSql = xSql & "      , IsNull(TMP_食材管理設定.[発注支援計算方法] , 0) AS 発注支援計算方法"
        xSql = xSql & "      , IsNull(TMP_食材管理設定.[発注点]           , 0) AS 発注点"
        xSql = xSql & "      , IsNull(TMP_食材管理設定.[適正在庫数]       , 0) AS 適正在庫数"
        xSql = xSql & "      , IsNull(TMP_食材管理設定.[発注定量_単価単位], 0) AS 定量数"
    End If
    xSql = xSql & "      , TMP_棚卸.[棚卸数] "
    If apintHatchuSupportFloorFlag = 1 Then
        xSql = xSql & "      , FLOOR(TMP_在庫.[理論在庫数]) AS 理論在庫数_発注要否判定用 "
        xSql = xSql & "      , FLOOR(TMP_在庫.[理論在庫数]) AS 理論在庫数_発注数計算用 "
    Else
        If apintHatchuSupportYouhiKubun = 2 Then
            xSql = xSql & "      , [dbo].[fn_金額計算_小数端数処理](TMP_在庫.[理論在庫数], 2, 0) AS 理論在庫数_発注要否判定用 "
        Else
            xSql = xSql & "      , CASE WHEN IsNull(小数発注, 0) = 1 "
            xSql = xSql & "             THEN [dbo].[fn_金額計算_小数端数処理](TMP_在庫.[理論在庫数], 2, 0) "
            xSql = xSql & "             ELSE FLOOR(TMP_在庫.[理論在庫数]) "
            xSql = xSql & "         END AS 理論在庫数_発注要否判定用 "
        End If
        xSql = xSql & "      , CASE WHEN IsNull(小数発注, 0) = 1 "
        xSql = xSql & "             THEN [dbo].[fn_金額計算_小数端数処理](TMP_在庫.[理論在庫数], 2, 0) "
        xSql = xSql & "             ELSE FLOOR(TMP_在庫.[理論在庫数]) "
        xSql = xSql & "         END AS 理論在庫数_発注数計算用 "
    End If
    
    xSql = xSql & "    FROM [WH_発注入力更新2014] AS TMP_発注入力 WITH(NOLOCK)"
    
    'TMP_食材管理設定
    If apintHatchuSupportCompositeKubun = 1 Then
        '[M_発注ｺﾝﾄﾛｰﾙ].[発注支援複合設定区分] = 1 の場合、店舗設定、業態設定の両方を参照
        xSql = xSql & "    LEFT JOIN [M_食材管理設定] AS TMP_業態_食材管理設定 WITH(NOLOCK) "
        xSql = xSql & "      ON TMP_業態_食材管理設定.[企業CD] = ? "
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        xSql = xSql & "     AND TMP_業態_食材管理設定.[業態CD] = ( SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ? ) "
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        xSql = xSql & "     AND TMP_業態_食材管理設定.[店舗CD] = 0 "
        xSql = xSql & "     AND TMP_業態_食材管理設定.[部門CD] = 0 "
        xSql = xSql & "     AND TMP_業態_食材管理設定.[企業食材CD] = TMP_発注入力.[食材CD] "
        xSql = xSql & "     AND TMP_業態_食材管理設定.[発注点数量ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(apintHatchuAmountPatternCD, 4, 0)     '発注点数量ﾊﾟﾀｰﾝCD

        xSql = xSql & "    LEFT JOIN [M_食材管理設定] AS TMP_店舗_食材管理設定 WITH(NOLOCK) "
        xSql = xSql & "      ON TMP_店舗_食材管理設定.[企業CD] = TMP_発注入力.[企業CD] "
        xSql = xSql & "     AND TMP_店舗_食材管理設定.[業態CD] = 0 "
        xSql = xSql & "     AND TMP_店舗_食材管理設定.[店舗CD] = ? "
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        xSql = xSql & "     AND TMP_店舗_食材管理設定.[部門CD] = 0 "
        xSql = xSql & "     AND TMP_店舗_食材管理設定.[企業食材CD] = TMP_発注入力.[食材CD] "
        xSql = xSql & "     AND TMP_店舗_食材管理設定.[発注点数量ﾊﾟﾀｰﾝCD] = ? "
        Call xParameterList.AddNumeric(apintHatchuAmountPatternCD, 4, 0)     '発注点数量ﾊﾟﾀｰﾝCD
    Else
        '上記以外の場合、店舗設定、または業態設定のどちらかを参照
        Select Case apintHatchuAmountPatternKubun
        Case P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_GYOTAI
            '業態設定を使用する場合
            xSql = xSql & "    LEFT JOIN [M_食材管理設定] AS TMP_食材管理設定 WITH(NOLOCK) "
            xSql = xSql & "      ON TMP_食材管理設定.[企業CD] = ? "
            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
            xSql = xSql & "     AND TMP_食材管理設定.[業態CD] = ( SELECT [業態CD] FROM [M_店舗] WHERE [企業CD] = ? AND [店舗CD] = ? ) "
            Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
            Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
            xSql = xSql & "     AND TMP_食材管理設定.[店舗CD] = 0 "
            xSql = xSql & "     AND TMP_食材管理設定.[部門CD] = 0 "
            xSql = xSql & "     AND TMP_食材管理設定.[企業食材CD] = TMP_発注入力.[食材CD] "
            xSql = xSql & "     AND TMP_食材管理設定.[発注点数量ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(apintHatchuAmountPatternCD, 4, 0)     '発注点数量ﾊﾟﾀｰﾝCD
        Case P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_TENPO
            '店舗設定を使用する場合
            xSql = xSql & "    LEFT JOIN [M_食材管理設定] AS TMP_食材管理設定 WITH(NOLOCK) "
            xSql = xSql & "      ON TMP_食材管理設定.[企業CD] = TMP_発注入力.[企業CD] "
            xSql = xSql & "     AND TMP_食材管理設定.[業態CD] = 0 "
            xSql = xSql & "     AND TMP_食材管理設定.[店舗CD] = ? "
            Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
            xSql = xSql & "     AND TMP_食材管理設定.[部門CD] = 0 "
            xSql = xSql & "     AND TMP_食材管理設定.[企業食材CD] = TMP_発注入力.[食材CD] "
            xSql = xSql & "     AND TMP_食材管理設定.[発注点数量ﾊﾟﾀｰﾝCD] = ? "
            Call xParameterList.AddNumeric(apintHatchuAmountPatternCD, 4, 0)     '発注点数量ﾊﾟﾀｰﾝCD
        End Select
    End If
    
    'TMP_棚卸
    xSql = xSql & "      LEFT JOIN ( "
    xSql = xSql & "        SELECT"
    xSql = xSql & "          [G_棚卸F].[部門CD]"
    xSql = xSql & "          , [G_棚卸F].[企業食材CD]"
    xSql = xSql & "          , [G_棚卸F].[棚卸数] "
    xSql = xSql & "        FROM [G_棚卸F] WITH(NOLOCK) "
    xSql = xSql & "        WHERE"
    xSql = xSql & "          企業CD = ?"
    xSql = xSql & "          AND 店舗CD = ?"
    xSql = xSql & "          AND 年月日 = ?"
    xSql = xSql & "      ) AS TMP_棚卸 "
    xSql = xSql & "        ON TMP_棚卸.[企業食材CD] = TMP_発注入力.[食材CD] "
    xSql = xSql & "        AND TMP_棚卸.[部門CD] = TMP_発注入力.[部門CD]"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddVarchar(apstrTanaoroshiDate, 10)             '棚卸日
    
    'TMP_在庫
    xCalculateSqlParts = ""
    xCalculateSqlParts = xCalculateSqlParts & "ISNULL([G_在庫F].[現在庫数], 0)"
    xCalculateSqlParts = xCalculateSqlParts & "    - (ISNULL(wk_仕入伝票.発注想定日後の仕入数量, 0) + ISNULL(wk_振替入庫.発注想定日後の振替数量, 0)) "
    xCalculateSqlParts = xCalculateSqlParts & "    + (ISNULL(wk_出庫.発注想定日後の出庫数量, 0) + ISNULL(wk_返品伝票.発注想定日後の返品数量, 0) + ISNULL(wk_振替出庫.発注想定日後の振替数量, 0)) "
    xCalculateSqlParts = xCalculateSqlParts & "    + ISNULL(wk_入出荷予定伝票.発注想定日までの未検品_入庫, 0) - ISNULL(wk_入出荷予定伝票.発注想定日までの未検品_返品, 0)"
    If apintHacchuSupportUriageShukkoMishoriKamiKubun = 1 Then
        '発注支援売上出庫未処理加味する
        xCalculateSqlParts = xCalculateSqlParts & " - ISNULL(wk_売上出庫未処理.売上数量, ISNULL(wk_速報売上出庫未処理.売上数量, 0))"
    End If
    xSql = xSql & "      LEFT JOIN ( "
    xSql = xSql & "        SELECT [G_在庫F].[企業CD] "
    xSql = xSql & "              ,[G_在庫F].[店舗CD] "
    xSql = xSql & "              ,[G_在庫F].[部門CD] "
    xSql = xSql & "              ,[G_在庫F].[企業食材CD] "
    xSql = xSql & "              ,CASE WHEN (" & xCalculateSqlParts & ") < 0 "
    xSql = xSql & "                    THEN 0 "
    xSql = xSql & "                    ELSE (" & xCalculateSqlParts & ") "
    xSql = xSql & "               END AS 理論在庫数 "
    xSql = xSql & "          FROM [G_在庫F] "
    xSql = xSql & "          LEFT JOIN (SELECT HF.[企業CD] "
    xSql = xSql & "                           ,HF.[店舗CD] "
    xSql = xSql & "                           ,HF.[部門CD] "
    xSql = xSql & "                           ,MF.[企業食材CD] "
    xSql = xSql & "                           ,SUM(MF.[仕入数量]) AS 発注想定日後の仕入数量 "
    xSql = xSql & "                       FROM [S_仕入伝票HF] AS HF "
    xSql = xSql & "                      INNER JOIN [S_仕入伝票MF] AS MF "
    xSql = xSql & "                         ON MF.[企業CD]       = HF.[企業CD] "
    xSql = xSql & "                        AND MF.[企業伝票番号] = HF.[企業伝票番号] "
    xSql = xSql & "                      WHERE HF.[企業CD]     = ? "
    xSql = xSql & "                        AND HF.[店舗CD]     = ? "
    xSql = xSql & "                        AND HF.[部門CD]     = ? "
    xSql = xSql & "                        AND HF.[精算仕入日] > ? "
    xSql = xSql & "                        AND HF.[伝票区分]   = 0 "
    xSql = xSql & "                      GROUP BY HF.[企業CD], HF.[店舗CD], HF.[部門CD], MF.[企業食材CD] "
    xSql = xSql & "                    ) AS wk_仕入伝票 "
    xSql = xSql & "            ON wk_仕入伝票.[企業CD]     = [G_在庫F].[企業CD] "
    xSql = xSql & "           AND wk_仕入伝票.[店舗CD]     = [G_在庫F].[店舗CD] "
    xSql = xSql & "           AND wk_仕入伝票.[部門CD]     = [G_在庫F].[部門CD] "
    xSql = xSql & "           AND wk_仕入伝票.[企業食材CD] = [G_在庫F].[企業食材CD] "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(xHatchuSoteibi, 10)                  '発注想定日
    xSql = xSql & "          LEFT JOIN (SELECT [G_振替F].[企業CD] "
    xSql = xSql & "                           ,[G_振替F].[振替先店舗CD] AS 店舗CD "
    xSql = xSql & "                           ,[G_振替F].[振替先部門CD] AS 部門CD "
    xSql = xSql & "                           ,[G_振替F].[企業食材CD] "
    xSql = xSql & "                           ,SUM([G_振替F].[振替数量]) AS 発注想定日後の振替数量 "
    xSql = xSql & "                       FROM [G_振替F] "
    xSql = xSql & "                      WHERE [G_振替F].[企業CD]       = ? "
    xSql = xSql & "                        AND [G_振替F].[振替先店舗CD] = ? "
    xSql = xSql & "                        AND [G_振替F].[振替先部門CD] = ? "
    xSql = xSql & "                        AND [G_振替F].[振替日]       > ? "
    xSql = xSql & "                      GROUP BY [G_振替F].[企業CD] "
    xSql = xSql & "                              ,[G_振替F].[振替先店舗CD] "
    xSql = xSql & "                              ,[G_振替F].[振替先部門CD] "
    xSql = xSql & "                              ,[G_振替F].[企業食材CD] "
    xSql = xSql & "                    ) AS wk_振替入庫 "
    xSql = xSql & "            ON wk_振替入庫.[企業CD]     = [G_在庫F].[企業CD] "
    xSql = xSql & "           AND wk_振替入庫.[店舗CD]     = [G_在庫F].[店舗CD] "
    xSql = xSql & "           AND wk_振替入庫.[部門CD]     = [G_在庫F].[部門CD] "
    xSql = xSql & "           AND wk_振替入庫.[企業食材CD] = [G_在庫F].[企業食材CD] "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(xHatchuSoteibi, 10)                  '発注想定日
    xSql = xSql & "          LEFT JOIN (SELECT [G_出庫F].[企業CD] "
    xSql = xSql & "                           ,[G_出庫F].[店舗CD] "
    xSql = xSql & "                           ,[G_出庫F].[部門CD] "
    xSql = xSql & "                           ,[G_出庫F].[企業食材CD] "
    xSql = xSql & "                           ,SUM([G_出庫F].[出庫数量]) AS 発注想定日後の出庫数量 "
    xSql = xSql & "                       FROM [G_出庫F] "
    xSql = xSql & "                      WHERE [G_出庫F].[企業CD]   = ? "
    xSql = xSql & "                        AND [G_出庫F].[店舗CD]   = ? "
    xSql = xSql & "                        AND [G_出庫F].[部門CD]   = ? "
    xSql = xSql & "                        AND [G_出庫F].[出庫日]   > ? "
    xSql = xSql & "                        AND [G_出庫F].[出庫区分] = 1 "
    xSql = xSql & "                      GROUP BY [G_出庫F].[企業CD] "
    xSql = xSql & "                           ,[G_出庫F].[店舗CD] "
    xSql = xSql & "                           ,[G_出庫F].[部門CD] "
    xSql = xSql & "                           ,[G_出庫F].[企業食材CD] "
    xSql = xSql & "                    ) AS wk_出庫 "
    xSql = xSql & "            ON wk_出庫.[企業CD]     = [G_在庫F].[企業CD] "
    xSql = xSql & "           AND wk_出庫.[店舗CD]     = [G_在庫F].[店舗CD] "
    xSql = xSql & "           AND wk_出庫.[部門CD]     = [G_在庫F].[部門CD] "
    xSql = xSql & "           AND wk_出庫.[企業食材CD] = [G_在庫F].[企業食材CD] "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(xHatchuSoteibi, 10)                  '発注想定日
    xSql = xSql & "          LEFT JOIN (SELECT HF.[企業CD] "
    xSql = xSql & "                           ,HF.[店舗CD] "
    xSql = xSql & "                           ,HF.[部門CD] "
    xSql = xSql & "                           ,MF.[企業食材CD] "
    xSql = xSql & "                           ,SUM(MF.[仕入数量]) AS 発注想定日後の返品数量 "
    xSql = xSql & "                       FROM [S_仕入伝票HF] AS HF "
    xSql = xSql & "                      INNER JOIN [S_仕入伝票MF] AS MF "
    xSql = xSql & "                         ON MF.[企業CD]       = HF.[企業CD] "
    xSql = xSql & "                        AND MF.[企業伝票番号] = HF.[企業伝票番号] "
    xSql = xSql & "                      WHERE HF.[企業CD]     = ? "
    xSql = xSql & "                        AND HF.[店舗CD]     = ? "
    xSql = xSql & "                        AND HF.[部門CD]     = ? "
    xSql = xSql & "                        AND HF.[精算仕入日] > ? "
    xSql = xSql & "                        AND HF.[伝票区分]   = 1 "
    xSql = xSql & "                      GROUP BY HF.[企業CD] "
    xSql = xSql & "                           ,HF.[店舗CD] "
    xSql = xSql & "                           ,HF.[部門CD] "
    xSql = xSql & "                           ,MF.[企業食材CD] "
    xSql = xSql & "                    ) AS wk_返品伝票 "
    xSql = xSql & "            ON wk_返品伝票.[企業CD]     = [G_在庫F].[企業CD] "
    xSql = xSql & "           AND wk_返品伝票.[店舗CD]     = [G_在庫F].[店舗CD] "
    xSql = xSql & "           AND wk_返品伝票.[部門CD]     = [G_在庫F].[部門CD] "
    xSql = xSql & "           AND wk_返品伝票.[企業食材CD] = [G_在庫F].[企業食材CD] "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(xHatchuSoteibi, 10)                  '発注想定日
    xSql = xSql & "          LEFT JOIN (SELECT [G_振替F].[企業CD] "
    xSql = xSql & "                           ,[G_振替F].[振替元店舗CD] AS 店舗CD "
    xSql = xSql & "                           ,[G_振替F].[振替元部門CD] AS 部門CD "
    xSql = xSql & "                           ,[G_振替F].[企業食材CD] "
    xSql = xSql & "                           ,SUM([G_振替F].[振替数量]) AS 発注想定日後の振替数量 "
    xSql = xSql & "                       FROM [G_振替F] "
    xSql = xSql & "                      WHERE [G_振替F].[企業CD]       = ? "
    xSql = xSql & "                        AND [G_振替F].[振替元店舗CD] = ? "
    xSql = xSql & "                        AND [G_振替F].[振替元部門CD] = ? "
    xSql = xSql & "                        AND [G_振替F].[振替日]   > ? "
    xSql = xSql & "                      GROUP BY [G_振替F].[企業CD] "
    xSql = xSql & "                           ,[G_振替F].[振替元店舗CD] "
    xSql = xSql & "                           ,[G_振替F].[振替元部門CD] "
    xSql = xSql & "                           ,[G_振替F].[企業食材CD] "
    xSql = xSql & "                    ) AS wk_振替出庫 "
    xSql = xSql & "            ON wk_振替出庫.[企業CD]     = [G_在庫F].[企業CD] "
    xSql = xSql & "           AND wk_振替出庫.[店舗CD]     = [G_在庫F].[店舗CD] "
    xSql = xSql & "           AND wk_振替出庫.[部門CD]     = [G_在庫F].[部門CD] "
    xSql = xSql & "           AND wk_振替出庫.[企業食材CD] = [G_在庫F].[企業食材CD] "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(xHatchuSoteibi, 10)                  '発注想定日
    xSql = xSql & "          LEFT HASH JOIN (SELECT HF.[企業CD] "
    xSql = xSql & "                           ,HF.[店舗CD] "
    xSql = xSql & "                           ,HF.[部門CD] "
    xSql = xSql & "                           ,MF.[企業食材CD] "
    xSql = xSql & "                           ,SUM(CASE WHEN HF.[伝票区分] = 0 THEN MF.[仕入数量] ELSE 0 END) AS 発注想定日までの未検品_入庫 "
    xSql = xSql & "                           ,SUM(CASE WHEN HF.[伝票区分] = 1 THEN MF.[仕入数量] ELSE 0 END) AS 発注想定日までの未検品_返品 "
    xSql = xSql & "                       FROM [S_入出荷予定伝票HF] AS HF "
    xSql = xSql & "                      INNER JOIN [S_入出荷予定伝票MF] AS MF "
    xSql = xSql & "                         ON MF.[企業CD]       = HF.[企業CD] "
    xSql = xSql & "                        AND MF.[企業伝票番号] = HF.[企業伝票番号] "
    xSql = xSql & "                      WHERE HF.[企業CD]     = ? "
    xSql = xSql & "                        AND HF.[店舗CD]     = ? "
    xSql = xSql & "                        AND HF.[部門CD]     = ? "
    xSql = xSql & "                        AND HF.[精算仕入日] >= ? "
    xSql = xSql & "                        AND HF.[精算仕入日] <= ? "
    xSql = xSql & "                        AND HF.[検品ﾌﾗｸﾞ]   = 0 "
    xSql = xSql & "                      GROUP BY HF.[企業CD] "
    xSql = xSql & "                           ,HF.[店舗CD] "
    xSql = xSql & "                           ,HF.[部門CD] "
    xSql = xSql & "                           ,MF.[企業食材CD] "
    xSql = xSql & "                    ) AS wk_入出荷予定伝票 "
    xSql = xSql & "            ON wk_入出荷予定伝票.[企業CD]     = [G_在庫F].[企業CD] "
    xSql = xSql & "           AND wk_入出荷予定伝票.[店舗CD]     = [G_在庫F].[店舗CD] "
    xSql = xSql & "           AND wk_入出荷予定伝票.[部門CD]     = [G_在庫F].[部門CD] "
    xSql = xSql & "           AND wk_入出荷予定伝票.[企業食材CD] = [G_在庫F].[企業食材CD] "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(Left(apstrCreateDateTime, 10), 10)   '作成日時
    Call xParameterList.AddVarchar(xHatchuSoteibi, 10)                  '発注想定日
    If apintHacchuSupportUriageShukkoMishoriKamiKubun = 1 Then
        '発注支援売上出庫未処理加味する
        '・メニュー別売上数×レシピ展開数
        xSql = xSql & " LEFT HASH JOIN ("
        xSql = xSql & "     SELECT "
        xSql = xSql & "      [A_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "     ,[A_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "     ,[TMP_レシピ展開_メニュー].[企業食材CD]"
        xSql = xSql & "     ,Convert(Money, SUM(ROUND([A_日別ﾒﾆｭｰF].[数量] * [TMP_レシピ展開_メニュー].[食材利用量], 3))) AS 売上数量"
        xSql = xSql & "      FROM [A_日別ﾒﾆｭｰF] WITH(NOLOCK)"
        xSql = xSql & "      LEFT JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & "      ON [M_店舗].[企業CD] = [A_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "      AND [M_店舗].[店舗CD] = [A_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "      LEFT LOOP JOIN [TMP_レシピ展開_メニュー]"
        xSql = xSql & "      ON [TMP_レシピ展開_メニュー].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[業態CD] = [M_店舗].[業態CD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [A_日別ﾒﾆｭｰF].[ﾒﾆｭｰCD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[開始日] <= [A_日別ﾒﾆｭｰF].[売上日]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[終了日] > [A_日別ﾒﾆｭｰF].[売上日]"
        xSql = xSql & "      WHERE [A_日別ﾒﾆｭｰF].[企業CD] = ?"
        xSql = xSql & "      AND [A_日別ﾒﾆｭｰF].[店舗CD] = ?"
        xSql = xSql & "      AND [A_日別ﾒﾆｭｰF].[売上日] IN (FORMAT(DATEADD(DAY, -1, GETDATE()), 'yyyy/MM/dd'), FORMAT(GETDATE(), 'yyyy/MM/dd'))"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[自動生産入庫対象フラグ] = 0"
        xSql = xSql & "      AND ([TMP_レシピ展開_メニュー].[出庫対象フラグ] = 1 OR [TMP_レシピ展開_メニュー].[自動生産出庫対象フラグ] = 1)"
        xSql = xSql & "      AND EXISTS (SELECT * FROM [G_売上出庫対象F] WITH(NOLOCK)"
        xSql = xSql & "      WHERE [G_売上出庫対象F].[企業CD] = [A_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "      AND [G_売上出庫対象F].[店舗CD] = [A_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "      AND [G_売上出庫対象F].[売上日] = [A_日別ﾒﾆｭｰF].[売上日]"
        xSql = xSql & "     )"
        xSql = xSql & "      GROUP BY"
        xSql = xSql & "      [A_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "     ,[A_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "     ,[TMP_レシピ展開_メニュー].[企業食材CD]"
        xSql = xSql & ") AS wk_売上出庫未処理 "
        xSql = xSql & "  ON wk_売上出庫未処理.[企業CD]     = [G_在庫F].[企業CD] "
        xSql = xSql & " AND wk_売上出庫未処理.[店舗CD]     = [G_在庫F].[店舗CD] "
        xSql = xSql & " AND wk_売上出庫未処理.[企業食材CD] = [G_在庫F].[企業食材CD] "
        '・速報メニュー別売上数×レシピ展開数 (※該当日の通常売上がない場合のみ)
        xSql = xSql & " LEFT HASH JOIN ("
        xSql = xSql & "     SELECT "
        xSql = xSql & "      [A_速報_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "     ,[A_速報_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "     ,[TMP_レシピ展開_メニュー].[企業食材CD]"
        xSql = xSql & "     ,Convert(Money, SUM(ROUND([A_速報_日別ﾒﾆｭｰF].[数量] * [TMP_レシピ展開_メニュー].[食材利用量], 3))) AS 売上数量"
        xSql = xSql & "      FROM [A_速報_日別ﾒﾆｭｰF] WITH(NOLOCK)"
        xSql = xSql & "      LEFT JOIN [M_店舗] WITH(NOLOCK)"
        xSql = xSql & "      ON [M_店舗].[企業CD] = [A_速報_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "      AND [M_店舗].[店舗CD] = [A_速報_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "      LEFT LOOP JOIN [TMP_レシピ展開_メニュー]"
        xSql = xSql & "      ON [TMP_レシピ展開_メニュー].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[業態CD] = [M_店舗].[業態CD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[ﾒﾆｭｰCD] = [A_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰCD]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[開始日] <= [A_速報_日別ﾒﾆｭｰF].[売上日]"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[終了日] > [A_速報_日別ﾒﾆｭｰF].[売上日]"
        xSql = xSql & "      WHERE [A_速報_日別ﾒﾆｭｰF].[企業CD] = ?"
        xSql = xSql & "      AND [A_速報_日別ﾒﾆｭｰF].[店舗CD] = ?"
        xSql = xSql & "      AND [A_速報_日別ﾒﾆｭｰF].[売上日] IN (FORMAT(DATEADD(DAY, -1, GETDATE()), 'yyyy/MM/dd'), FORMAT(GETDATE(), 'yyyy/MM/dd'))"
        xSql = xSql & "      AND NOT EXISTS "
        xSql = xSql & "      (SELECT * FROM [A_日別ﾒﾆｭｰF] WITH(NOLOCK) "
        xSql = xSql & "       WHERE [A_日別ﾒﾆｭｰF].[企業CD] = [A_速報_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "       AND [A_日別ﾒﾆｭｰF].[店舗CD] = [A_速報_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "       AND [A_日別ﾒﾆｭｰF].[売上日] = [A_速報_日別ﾒﾆｭｰF].[売上日]"
        xSql = xSql & "      )"
        xSql = xSql & "      AND [TMP_レシピ展開_メニュー].[自動生産入庫対象フラグ] = 0"
        xSql = xSql & "      AND ([TMP_レシピ展開_メニュー].[出庫対象フラグ] = 1 OR [TMP_レシピ展開_メニュー].[自動生産出庫対象フラグ] = 1)"
        xSql = xSql & "      GROUP BY"
        xSql = xSql & "      [A_速報_日別ﾒﾆｭｰF].[企業CD]"
        xSql = xSql & "     ,[A_速報_日別ﾒﾆｭｰF].[店舗CD]"
        xSql = xSql & "     ,[TMP_レシピ展開_メニュー].[企業食材CD]"
        xSql = xSql & ") AS wk_速報売上出庫未処理 "
        xSql = xSql & "  ON wk_速報売上出庫未処理.[企業CD]     = [G_在庫F].[企業CD] "
        xSql = xSql & " AND wk_速報売上出庫未処理.[店舗CD]     = [G_在庫F].[店舗CD] "
        xSql = xSql & " AND wk_速報売上出庫未処理.[企業食材CD] = [G_在庫F].[企業食材CD] "
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        
    End If
    'G_在庫Fの絞込み（しておいた方が速度がレスポンスが早いため）
    xSql = xSql & "       WHERE [G_在庫F].[企業CD] = ? "
    xSql = xSql & "         AND [G_在庫F].[店舗CD] = ? "
    xSql = xSql & "         AND [G_在庫F].[部門CD] = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    xSql = xSql & "      ) AS TMP_在庫 "
    xSql = xSql & "        ON TMP_在庫.[企業CD]     = TMP_発注入力.[企業CD] "
    xSql = xSql & "       AND TMP_在庫.[店舗CD]     = TMP_発注入力.[店舗CD] "
    xSql = xSql & "       AND TMP_在庫.[部門CD]     = TMP_発注入力.[部門CD] "
    xSql = xSql & "       AND TMP_在庫.[企業食材CD] = TMP_発注入力.[食材CD] "

    xSql = xSql & "    WHERE"
    xSql = xSql & "      TMP_発注入力.[作成日時] = ? "
    xSql = xSql & "      AND TMP_発注入力.[AspitID] = ? "
    xSql = xSql & "  ) AS Wk_自動計算 "
    xSql = xSql & "    ON Wk_自動計算.[食材CD] = [WH_発注入力更新2014].[食材CD] "
    xSql = xSql & "    AND Wk_自動計算.[納品日] = [WH_発注入力更新2014].[納品日] "
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    
    xSql = xSql & "WHERE "
    xSql = xSql & "  [WH_発注入力更新2014].[作成日時] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[AspitID] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[企業CD] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[店舗CD] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[部門CD] = ? "
    

    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD

	Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateHatchuSupportColumn", xSql, xParameterList)

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateHatchuSupportColumn(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    xParameterList.Clear()
    
    '【2.発注量と金額の自動計算を行う([M_食材管理設定]、[G_棚卸F]のデータが両方とも存在する食材のみ)】
    Dim xTempHacchuSuCeiled_1 '発注数（小数以下一位を切上げ）
    Dim xTempHacchuSuCeiled_2 '発注数（小数以下二位を切上げ）
    xTempHacchuSuCeiled_1 = " ROUND([WH_発注入力更新2014].[自動計算分] / [WH_発注入力更新2014].[入数] + 0.49, 0) "
    xTempHacchuSuCeiled_2 = " [dbo].[fn_金額計算_小数端数処理]( ([WH_発注入力更新2014].[自動計算分] / [WH_発注入力更新2014].[入数]) , 2, 2) "
    
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] "
    xSql = xSql & "SET"
    '発注量
    xCalculateColName_1 = cfIIf(apintHatchuSupportCalculateKubun = 1, "[WH_発注入力更新2014].[発注当日理論在庫]", "[WH_発注入力更新2014].[在庫数]")
    xSql = xSql & "   [WH_発注入力更新2014].[発注量] = CASE "
    xSql = xSql & "    WHEN [WH_発注入力更新2014].[発注点] >= " & xCalculateColName_1 & " "
    If apintHatchuSupportFloorFlag = 1 Then
        xSql = xSql & "    THEN " & xTempHacchuSuCeiled_1
    Else
        xSql = xSql & "    THEN CASE WHEN IsNull([WH_発注入力更新2014].[小数発注], 0) = 1"
        xSql = xSql & "              THEN " & xTempHacchuSuCeiled_2
        xSql = xSql & "              ELSE " & xTempHacchuSuCeiled_1
        xSql = xSql & "          END "
    End If
    xSql = xSql & "    ELSE 0"
    xSql = xSql & "    END "
    '金額
    xSql = xSql & "  ,[WH_発注入力更新2014].[金額] = CASE "
    xSql = xSql & "    WHEN [WH_発注入力更新2014].[発注点] >= " & xCalculateColName_1 & " "
    If apintHatchuSupportFloorFlag = 1 Then
        xSql = xSql & "    THEN ROUND(" & xTempHacchuSuCeiled_1 & " * [WH_発注入力更新2014].[入数] * [WH_発注入力更新2014].[単価] + 0.49, 0) "
    Else
        xSql = xSql & "    THEN CASE WHEN IsNull([WH_発注入力更新2014].[小数発注], 0) = 1"
        xSql = xSql & "              THEN ROUND(" & xTempHacchuSuCeiled_2 & " * [WH_発注入力更新2014].[入数] * [WH_発注入力更新2014].[単価] + 0.49, 0) "
        xSql = xSql & "              ELSE ROUND(" & xTempHacchuSuCeiled_1 & " * [WH_発注入力更新2014].[入数] * [WH_発注入力更新2014].[単価] + 0.49, 0) "
        xSql = xSql & "          END "
    End If
    xSql = xSql & "    ELSE 0"
    xSql = xSql & "    END "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [WH_発注入力更新2014].[作成日時] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[AspitID] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[企業CD] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[店舗CD] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[部門CD] = ? "
    xSql = xSql & "  AND " & xCalculateColName_1 & " IS NOT NULL "
    xSql = xSql & "  AND [WH_発注入力更新2014].[発注方法] <> '' "
    If Not apblnOverwriteFlag Then
        xSql = xSql & "  AND [WH_発注入力更新2014].[検索時発注量] = 0 "
    End If
    '複数配送ﾊﾟﾀｰﾝがある場合、納品日が最も近い配送ﾊﾟﾀｰﾝにのみ発注量をセットする
    xSql = xSql & "  AND [WH_発注入力更新2014].[配送ﾊﾟﾀｰﾝCD] = "
    xSql = xSql & "          (SELECT TOP 1 WK.[配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "             FROM [WH_発注入力更新2014] AS WK "
    xSql = xSql & "            WHERE WK.[作成日時]  = [WH_発注入力更新2014].[作成日時] "
    xSql = xSql & "              AND WK.[AspitID]   = [WH_発注入力更新2014].[AspitID] "
    xSql = xSql & "              AND WK.[企業CD]     = [WH_発注入力更新2014].[企業CD] "
    xSql = xSql & "              AND WK.[店舗CD]     = [WH_発注入力更新2014].[店舗CD] "
    xSql = xSql & "              AND WK.[部門CD]     = [WH_発注入力更新2014].[部門CD] "
    xSql = xSql & "              AND WK.[指定科目CD] = [WH_発注入力更新2014].[指定科目CD] "
    xSql = xSql & "              AND WK.[食材CD]     = [WH_発注入力更新2014].[食材CD] "
    xSql = xSql & "            ORDER BY [納品日], [配送ﾊﾟﾀｰﾝCD] "
    xSql = xSql & "          ) "
    
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateHatchuSupportColumn(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If    
    
    xParameterList.Clear()
    
    '【3.自動計算が行われたレコードに更新ﾌﾗｸﾞをたてる】
    xSql = ""
    xSql = xSql & "UPDATE [WH_発注入力更新2014] "
    xSql = xSql & "SET"
    xSql = xSql & "   [WH_発注入力更新2014].[更新ﾌﾗｸﾞ] = 1 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [WH_発注入力更新2014].[作成日時] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[AspitID] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[企業CD] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[店舗CD] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[部門CD] = ? "
    xSql = xSql & "  AND [WH_発注入力更新2014].[検索時発注量] <> [WH_発注入力更新2014].[発注量] "
    
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateHatchuSupportColumn(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If        
    
    Set xParameterList = Nothing
    afUpdateHatchuSupportColumn = True

End Function

'************************************************************************
'*  関数名      : afPrepareDisplayMeisai
'*  機能概要    : 明細部の表示前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.10.16 発注実績項目更新処理のレスポンスアップ修正 by 田坂
'************************************************************************
Function afPrepareDisplayMeisai()
    Dim xIdx
    Const CON_TEKIYO                = 2
    Const CON_HATCHUSHIMEZUMIRYO    = 9
    Const CON_ZENSHUJISSEKI         = 17
    Const CON_ZENKAIHATCHUBI        = 18
    Const CON_ZENKAIJISSEKI         = 19

	Call csMonitorLog("meisai_ajax.asp", "afPrepareDisplayMeisai")

    '初期化
    apTekiyo_DisplayFlag          = False   '摘要表示フラグ
    apHatchuShimeZumiRyoHyojiFlag = False   '発注締済量表示フラグ
    apZenshuJissekiHyojiFlag      = False   '前週実績表示フラグ
    apZenkaiHatchuBiHyojiFlag     = False   '前回発注日表示フラグ
    apZenkaiHatchuRyoHyojiFlag    = False   '前回発注量表示フラグ
    apHatchuCommentHyojiFlag      = False   '発注ｺﾒﾝﾄ表示フラグ
    For xIdx = 0 To Ubound(aparrHatchuHyojiKomoku,2)
        '摘要
        If CLng(aparrHatchuHyojiKomoku(0,xIdx)) = CON_TEKIYO Then
            apTekiyo_DisplayFlag = True
        End If
        '発注締済量
        If CLng(aparrHatchuHyojiKomoku(0,xIdx)) = CON_HATCHUSHIMEZUMIRYO Then
            apHatchuShimeZumiRyoHyojiFlag = True
        End If
        '前週実績
        If CLng(aparrHatchuHyojiKomoku(0,xIdx)) = CON_ZENSHUJISSEKI Then
            apZenshuJissekiHyojiFlag = True
        End If
        '前回発注日
        If CLng(aparrHatchuHyojiKomoku(0,xIdx)) = CON_ZENKAIHATCHUBI Then
            apZenkaiHatchuBiHyojiFlag = True
        End If
        '前回発注量
        If CLng(aparrHatchuHyojiKomoku(0,xIdx)) = CON_ZENKAIJISSEKI Then
            apZenkaiHatchuRyoHyojiFlag = True
        End If
    Next

    '発注基本マスタ情報を取得
    If Not afGetM_HatchuControl() Then
        Exit Function
    End If
	
    If apTekiyo_DisplayFlag = True Then
        '摘要表示の場合
        '摘要管理マスタ情報を取得
        If Not afGetM_TekiyoKanri() Then
            Exit Function
        End If
    End If

    '企業修正マスタ情報を取得
    If Not afGetM_KigyoShusei() Then
        Exit Function
    End If
    
    If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_ADDITIONAL Then
        '即受追加発注の場合
        '取引設定マスタ情報を取得
        '(通常発注の場合発注ｺﾒﾝﾄ入力ボタンは常に非表示)
        If Not afGetM_TorihikiSettei(CLng(Request("lngShiiresakiCD")), apHatchuCommentHyojiFlag) Then
            Exit Function
        End If
    End If
    

    afPrepareDisplayMeisai = True
End Function

'************************************************************************
'*  関数名      : afGetM_HatchuControl
'*  機能概要    : 発注基本マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_HatchuControl()
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
    Dim xResultCode
	
    afGetM_HatchuControl = False

	Call csMonitorLog("meisai_ajax.asp", "afGetM_HatchuControl")

	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M.合計金額表示内容_合算金額 "
    xSql = xSql & "    , M.合計金額表示内容_発注締済 "
    xSql = xSql & "    , M.合計金額表示内容_未締 "
    xSql = xSql & "    , M.ｵｰﾀﾞｰﾌﾞｯｸ設定有無 "
    xSql = xSql & "    , M.発注入力ﾃﾞｰﾀの締時機 "
    xSql = xSql & "FROM M_発注ｺﾝﾄﾛｰﾙ AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetM_HatchuControl", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_HatchuControl(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apGokeiKingakuHyojinaiyo_GassanKingaku_DisplayFlag   = CBool(xTempTable(0,0)) '合計金額表示内容_合算金額
        apGokeiKingakuHyojinaiyo_HatchuShimeZumi_DisplayFlag = CBool(xTempTable(1,0)) '合計金額表示内容_発注締済
        apGokeiKingakuHyojinaiyo_MiShime_DisplayFlag         = CBool(xTempTable(2,0)) '合計金額表示内容_未締
        apShimeJikiKubun                                     = CLng(xTempTable(4,0))  '発注入力ﾃﾞｰﾀの締時機
        'OB設定
        If Not CBool(xTempTable(3,0)) Then
            '発注基本設定マスタでｵｰﾀﾞｰﾌﾞｯｸ設定有無 = 0(設定しない)の場合
            apObSettei_DisplayFlag = False      '表示しない
        Else
            If (CStr(Session("wk_ComType")) = CON_TENPO) And (CLng(Request("intHatchuBunruiTempoGyotaiKubun")) = 0) And CLng(Request("intHatchuBunruiOrderBookSeigyoKubun")) = 9 Then
                '店舗ログイン時 かつ 選択発注分類 = 0(店舗発注分類) かつ 選択発注分類のOB制御区分 = 9(制御不可) の場合、OB設定列を表示しない
                apObSettei_DisplayFlag = False
            Else
                '上記以外はOB設定列を表示する
                apObSettei_DisplayFlag = True

                Select Case CLng(xTempTable(3,0))
                Case 1
                    '≪発注基本マスタ．簡易ｵｰﾀﾞｰﾌﾞｯｸ機能を利用する≫ の場合
                    If CLng(Request("intHatchuBunruiCD")) = 0 Or CLng(Request("intHatchuBunruiCD")) = 99998 Or CLng(Request("intHatchuBunruiCD")) = 99999 Then
                        '◇画面発注分類＝選択なし OR  発注分類未登録食材 OR 発注分類全登録食材 の場合
                        '追加ボタンを表示
                        apObSetteiKubun = P_CON_OBSETTEI_ADD
                    ElseIf CLng(Request("intHatchuBunruiTempoGyotaiKubun")) = 0 Then
                        '◇画面発注分類＝マスタ上の店舗発注分類を選択 の場合
                        '削除ボタンを表示
                        apObSetteiKubun = P_CON_OBSETTEI_DELETE
                    ElseIf CLng(Request("intHatchuBunruiTempoGyotaiKubun")) = 1 Then
                        '◇画面発注分類＝マスタ上の業態発注分類を選択 の場合
                        'ボタン非表示
                        apObSetteiKubun = P_CON_OBSETTEI_HIDE
                    End If
                Case 2
                    '≪発注基本マスタ．ｵｰﾀﾞｰﾌﾞｯｸ（食材指定）画面をﾎﾟｯﾌﾟｱｯﾌﾟで表示する≫ の場合
                    '設定ボタンを表示
                    apObSetteiKubun = P_CON_OBSETTEI_SETTING
                End Select
            End If
        End If
		afGetM_HatchuControl = True
    Case SQL_DATA_NONE
        apProcessingResult = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    
	Set xParameterList = Nothing
	
End Function

'************************************************************************
'*  関数名      : afGetM_TekiyoKanri
'*  機能概要    : 摘要管理マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_TekiyoKanri()
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
    afGetM_TekiyoKanri = False

	Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax.asp", "afGetM_TekiyoKanri")

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM M_摘要管理 AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.摘要区分 <> 0"
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetM_TekiyoKanri", xSql, xParameterList)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList,"afGetM_TekiyoKanri(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apTekiyo_DisplayFlag = True
		afGetM_TekiyoKanri = True
    Case SQL_DATA_NONE
        apTekiyo_DisplayFlag = False
		afGetM_TekiyoKanri = True

    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing

End Function

'************************************************************************
'*  関数名      : afGetM_KigyoShusei
'*  機能概要    : M_企業修正 情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_KigyoShusei()
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
    Dim xTempTable()
    Dim xResultCode
	
    afGetM_KigyoShusei = False

	Set xParameterList = New ParameterList

	Call csMonitorLog("meisai_ajax.asp", "afGetM_KigyoShusei")

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    M.食の安心情報ｻｰﾋﾞｽ使用区分 "
    xSql = xSql & "FROM M_企業修正 AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetM_KigyoShusei", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_KigyoShusei(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apShokuNoAnshin_DisplayFlag = CBool(xTempTable(0,0)) '食の安心情報ｻｰﾋﾞｽ使用区分
		afGetM_KigyoShusei = True
    Case SQL_DATA_NONE
        apProcessingResult = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing

End Function

'************************************************************************
'*  関数名      : afGetM_TorihikiSettei
'*  機能概要    : M_取引設定の情報取得（発注コメント使用有無の判断）
'*  引数        : vShiiresakiCd 仕入先CD
'*              : rHachuCommentUseFlg 発注コメント使用有無(true 使用可 false 使用不可)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.12.24 発注支援対応 新規作成 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_TorihikiSettei(ByVal vShiiresakiCd, ByRef rHachuCommentUseFlg)
    Dim xSql
	Dim xParameterList
    Dim xResultCode

    afGetM_TorihikiSettei = False
    
    Call csMonitorLog("meisai_ajax.asp", "afGetM_TorihikiSettei")

	rHachuCommentUseFlg = False
	If cfRequestToCLng(("intHaisoBumonCD"),0) <> 0 Then
	    '配送部門への発注の場合は発注コメントを使用しない
	    afGetM_TorihikiSettei = True
	    Exit Function
	End If
	
	'◆発注コメント使用有無判断
	Set xParameterList = New ParameterList

    xSql = ""
	xSql = xSql & " SELECT 発注時ｺﾒﾝﾄ使用区分 "
	xSql = xSql & " FROM M_取引設定 WITH (NOLOCK)"
	xSql = xSql & " WHERE M_取引設定.企業CD=?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
	xSql = xSql & "   AND M_取引設定.仕入先CD=?"
    Call xParameterList.AddNumeric(vShiiresakiCd, 8, 0)      	'仕入先CD
	xSql = xSql & "   AND M_取引設定.発注時コメント使用区分 = 1"

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetM_TorihikiSettei(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rHachuCommentUseFlg = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	xParameterList.Clear()

    afGetM_TorihikiSettei = True
End Function


Function afGetWorkData()
'************************************************************************
'*  関数名      : afGetWorkData
'*  機能概要    : ワークデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】発注済検索・全部門の場合のサブクエリの記述を修正 by 吉村
'*              : Rev 17.8.10  No.17_043 全部門選択時におけるSQL処理速度改善 by 松尾
'*              : Rev 19.6.18  No.19_007 イートアンド新受発注対応 by 松尾
'*              : Rev 21.8.6   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
	Dim xSql
	Dim xSql_From
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xPageHoukou         '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
	Dim xMaxCount			'データ表示件数
    Dim xResultCode

	Call csMonitorLog("meisai_ajax.asp", "afGetWorkData1")
	
    xPageHoukou   = cfRequestToCLng("intMeisai_PageHoukou",0)
	xMaxCount     = cfRequestToCLng("intMeisai_MaxCount",10)
	aplngRcdNumber= cfRequestToCLng("lngMeisai_RcdNumber",0)

	Set xParameterList = New ParameterList

    xSql = ""
    If Request("intZenBumonFlag") = 1 Then
        '全部門の場合
        xSql = xSql & "SELECT DISTINCT"
        xSql = xSql & "      CASE  "
        xSql = xSql & "        WHEN MAX(W.摘要CD) <> 0 OR MAX(W.摘要文言) <> '' "
        xSql = xSql & "            THEN '有'  "
        xSql = xSql & "            ELSE ''  "
        xSql = xSql & "        END  AS 摘要 "
        xSql = xSql & "    , W.食材名 + CASE ISNULL(W.規格, '')  "
        xSql = xSql & "                    WHEN '' THEN ''  "
        xSql = xSql & "                    ELSE '【' + W.規格 + '】'  "
        xSql = xSql & "                    END                 AS '食材名【規格】' "
        xSql = xSql & "    , W.納品日 "
        xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "    , '' AS '＊マーク' "
        xSql = xSql & "    , 0 AS 発注量 "          ' 5
        xSql = xSql & "    , SUM(W.発注締済量)                 AS 合計発注締済量 "
        xSql = xSql & "    , SUM(W.発注量) + SUM(W.発注締済量) AS 合計発注量 "
        xSql = xSql & "    , W.発注単位 "
        xSql = xSql & "    , W.入数 "
        xSql = xSql & "    , W.単価 "               '10
        xSql = xSql & "    , W.発注単価 "
        xSql = xSql & "    , SUM(W.金額) + SUM(W.締済金額) AS 金額 "
        xSql = xSql & "    , W.前週実績 "
        xSql = xSql & "    , MAX(W.前回発注日)                 AS 前回発注日 "
        xSql = xSql & "    , SUM(W.前回実績)                   AS 前回実績 " '15
        xSql = xSql & "    , W.仕入先名 "
        xSql = xSql & "    , W.大分類名 "
        xSql = xSql & "    , W.中分類名 "
        xSql = xSql & "    , W.単価単位 "
        xSql = xSql & "    , W.食材CD "             '20
    
        xSql = xSql & "    , W.業者食材CD "
        xSql = xSql & "    , W.食材ｶﾅ名 "
        xSql = xSql & "    , ''                                AS ID "
        xSql = xSql & "    , 0                                 AS 検索時発注量 "       
        xSql = xSql & "    , W.発注量制限数 "       '25
        xSql = xSql & "    , W.小数発注 "
        xSql = xSql & "    , SUM(W.締済金額)                   AS 締済金額 "
        xSql = xSql & "    , W.仕入先CD "
        xSql = xSql & "    , W.配送部門CD "
        xSql = xSql & "    , W.営業所CD "           '30
        xSql = xSql & "    , W.大分類CD "
        xSql = xSql & "    , W.科目CD "
        xSql = xSql & "    , W.中分類CD "
        xSql = xSql & "    , W.発注分類CD "
        xSql = xSql & "    , W.優先順位 "           '35
        xSql = xSql & "    , W.食材表示指定色 "
        xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "    , W.発注日 "
        xSql = xSql & "    , W.摘要区分 "
        xSql = xSql & "    , W.自動計算分 "         '40
        xSql = xSql & "    , W.在庫数 "
        xSql = xSql & "    , W.発注方法 "
        xSql = xSql & "    , W.発注点 "
        xSql = xSql & "    , W.適正在庫 "
        xSql = xSql & "    , W.定量数 "             '45
        xSql = xSql & "    , W.発注当日理論在庫 "
        
    Else
        '全部門でない場合
        xSql = xSql & "SELECT "
        xSql = xSql & "      CASE  "
        xSql = xSql & "        WHEN W.摘要CD <> 0 OR W.摘要文言 <> '' "
        xSql = xSql & "            THEN '有'  "
        xSql = xSql & "            ELSE ''  "
        xSql = xSql & "        END  AS 摘要 "
        xSql = xSql & "    , W.食材名 + CASE ISNULL(W.規格, '')  "
        xSql = xSql & "                    WHEN '' THEN ''  "
        xSql = xSql & "                    ELSE '【' + W.規格 + '】'  "
        xSql = xSql & "                    END AS '食材名【規格】' "
        xSql = xSql & "    , W.納品日 "
        xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "    , CASE W.更新ﾌﾗｸﾞ  "
        xSql = xSql & "        WHEN 1 THEN '＊'  "
        xSql = xSql & "        ELSE ''  "
        xSql = xSql & "        END AS '＊マーク' "
        xSql = xSql & "    , W.発注量 " ' 5
        xSql = xSql & "    , W.発注締済量 "
        xSql = xSql & "    , W.発注量 + W.発注締済量 AS 合計発注量 "
        xSql = xSql & "    , W.発注単位 "
        xSql = xSql & "    , W.入数 "
        xSql = xSql & "    , W.単価 "               '10
        xSql = xSql & "    , W.発注単価 "
        xSql = xSql & "    , W.金額 + W.締済金額 "
        xSql = xSql & "    , W.前週実績 "
        xSql = xSql & "    , W.前回発注日 "
        xSql = xSql & "    , W.前回実績 "           '15
        xSql = xSql & "    , W.仕入先名 "
        xSql = xSql & "    , W.大分類名 "
        xSql = xSql & "    , W.中分類名 "
        xSql = xSql & "    , W.単価単位 "
        xSql = xSql & "    , W.食材CD "             '20

        xSql = xSql & "    , W.業者食材CD "
        xSql = xSql & "    , W.食材ｶﾅ名 "
        xSql = xSql & "    , W.ID "
        xSql = xSql & "    , W.検索時発注量 "
        xSql = xSql & "    , W.発注量制限数 "       '25
        xSql = xSql & "    , W.小数発注 "
        xSql = xSql & "    , W.締済金額 "
        xSql = xSql & "    , W.仕入先CD "
        xSql = xSql & "    , W.配送部門CD "
        xSql = xSql & "    , W.営業所CD "           '30
        xSql = xSql & "    , W.大分類CD "
        xSql = xSql & "    , W.科目CD "
        xSql = xSql & "    , W.中分類CD "
        xSql = xSql & "    , W.発注分類CD "
        xSql = xSql & "    , W.優先順位 "           '35
        xSql = xSql & "    , W.食材表示指定色 "
        xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "    , W.発注日 "
        xSql = xSql & "    , W.摘要区分 "
        xSql = xSql & "    , W.自動計算分 "         '40
        xSql = xSql & "    , W.在庫数 "
        xSql = xSql & "    , W.発注方法 "
        xSql = xSql & "    , W.発注点 "
        xSql = xSql & "    , W.適正在庫 "
        xSql = xSql & "    , W.定量数 "             '45
        xSql = xSql & "    , W.発注当日理論在庫 "
    End If

    xSql_From = ""
    xSql_From = xSql_From & "FROM WH_発注入力更新2014 AS W WITH(NOLOCK) "
    xSql_From = xSql_From & "WHERE "
    xSql_From = xSql_From & "    W.作成日時 = ? "
    xSql_From = xSql_From & "    AND W.AspitID = ? "
    xSql_From = xSql_From & "    AND W.企業CD = ? "
    xSql_From = xSql_From & "    AND W.店舗CD = ? "

    If Request("intZenBumonFlag") = 0 Then
        xSql_From = xSql_From & "    AND W.部門CD = ? "
    End If

    Select Case CLng(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH_ENTERD,P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD
        If Request("intZenBumonFlag") = 0 Then
            xSql_From = xSql_From & "    AND W.検索時発注量 > 0 "
        Else
            xSql_From = ""
            xSql_From = xSql_From & "FROM(SELECT distinct "
            xSql_From = xSql_From & "   作成日時, AspitID, 企業CD, 店舗CD, 食材CD "
            xSql_From = xSql_From & "FROM "
            xSql_From = xSql_From & "   WH_発注入力更新2014 WITH(NOLOCK) "
            xSql_From = xSql_From & "WHERE "
            xSql_From = xSql_From & "   作成日時 = ? "
            xSql_From = xSql_From & "AND AspitID = ? "
            xSql_From = xSql_From & "AND 企業CD = ? "
            xSql_From = xSql_From & "AND 店舗CD = ? "
            xSql_From = xSql_From & "AND 検索時発注量 <> 0) WK "

            xSql_From = xSql_From & "LEFT JOIN "
            xSql_From = xSql_From & "   WH_発注入力更新2014 AS W WITH(NOLOCK) "
            xSql_From = xSql_From & "ON "
            xSql_From = xSql_From & "   W.作成日時 = WK.作成日時 "
            xSql_From = xSql_From & "AND W.AspitID = WK.AspitID "
            xSql_From = xSql_From & "AND W.企業CD = WK.企業CD "
            xSql_From = xSql_From & "AND W.店舗CD = WK.店舗CD "
            xSql_From = xSql_From & "AND W.食材CD = WK.食材CD "
        End If
    End Select

    xSql = xSql & xSql_From

    If Request("intZenBumonFlag") = 1 Then
        xSql = xSql & "GROUP BY "
        xSql = xSql & "      W.食材名 + CASE ISNULL(W.規格, '')  "
        xSql = xSql & "        WHEN '' THEN ''  "
        xSql = xSql & "        ELSE '【' + W.規格 + '】'  "
        xSql = xSql & "        END "
        xSql = xSql & "    , W.納品日 "
        xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "    , W.発注単位 "
        xSql = xSql & "    , W.入数 "
        xSql = xSql & "    , W.単価 "
        xSql = xSql & "    , W.発注単価 "
        xSql = xSql & "    , W.前週実績 "
        xSql = xSql & "    , W.仕入先名 "
        xSql = xSql & "    , W.大分類名 "
        xSql = xSql & "    , W.中分類名 "
        xSql = xSql & "    , W.単価単位 "
        xSql = xSql & "    , W.食材CD "
        xSql = xSql & "    , W.業者食材CD "
        xSql = xSql & "    , W.食材ｶﾅ名 "
        xSql = xSql & "    , W.発注量制限数 "
        xSql = xSql & "    , W.小数発注 "
        xSql = xSql & "    , W.仕入先CD "
        xSql = xSql & "    , W.配送部門CD "
        xSql = xSql & "    , W.営業所CD "
        xSql = xSql & "    , W.大分類CD "
        xSql = xSql & "    , W.科目CD "
        xSql = xSql & "    , W.中分類CD "
        xSql = xSql & "    , W.発注分類CD "
        xSql = xSql & "    , W.優先順位 "
        xSql = xSql & "    , W.食材表示指定色 "
        xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "    , W.発注日 "
        xSql = xSql & "    , W.摘要区分 "
        xSql = xSql & "    , W.自動計算分 "
        xSql = xSql & "    , W.在庫数 "
        xSql = xSql & "    , W.発注方法 "
        xSql = xSql & "    , W.発注点 "
        xSql = xSql & "    , W.適正在庫 "
        xSql = xSql & "    , W.定量数 "
        xSql = xSql & "    , W.発注当日理論在庫 "
    End If
    
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    " & cfRequestToCStrWithBASP("strHyojijunSql", objBASP)

    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0) '店舗CD
    If Request("intZenBumonFlag") = 0 Then
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0) '部門CD
    End If

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetWorkData1", xSql, xParameterList)

    apintMeisai_SqlResult = cfSelectPageData_CPT(xSql, xParameterList, xPageHoukou, xMaxCount, aplngRcdNumber, apintRcdCount, aparrMeisaiData, "afGetWorkData(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case apintMeisai_SqlResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
    	Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_DEL
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
    	Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
		apProcessingResult = cfIIf(cfSystemRetryPossible(apintMeisai_SqlResult), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Call csMonitorLog("meisai_ajax.asp", "afGetWorkData2")


	'全部門発注量取得
    If Request("intZenBumonFlag") = 1 Then
	    xSql = ""
	    xSql = xSql & "SELECT W.部門CD"            '0
	    xSql = xSql & "     , W.食材CD"            '1
        xSql = xSql & "     , CASE W.更新ﾌﾗｸﾞ "
        xSql = xSql & "        WHEN 1 THEN '＊'  "
        xSql = xSql & "        ELSE ''  "
        xSql = xSql & "        END AS '＊マーク' " '2
	    xSql = xSql & "     , W.発注量 "           '3
	    xSql = xSql & "     , W.ID "               '4
	    xSql = xSql & "     , W.検索時発注量 "     '5
	    xSql = xSql & "     , W.配送ﾊﾟﾀｰﾝCD "      '6
	    xSql = xSql & xSql_From

        xSql = xSql & " ORDER BY "
        xSql = xSql & "    " & cfRequestToCStrWithBASP("strHyojijunSql", objBASP)
        xSql = xSql & "    , W.部門CD "

		Call csSQLMonitorLog("meisai_ajax.asp", "afGetWorkData2", xSql, xParameterList)

        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, aparrMeisaiData_Zenbumon, "afGetWorkData(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
    	    Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_NG
		    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End Select

    End If

	Call csMonitorLog("meisai_ajax.asp", "afGetWorkData3")

    '未更新データの存在有無を取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & xSql_From
    xSql = xSql & "    AND W.更新ﾌﾗｸﾞ = 1 "

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetWorkData3", xSql, xParameterList)

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetWorkData(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apIsExistInputData = True
    Case SQL_DATA_NONE
        apIsExistInputData = False
    Case Else
        'SQL_NG
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Call csMonitorLog("meisai_ajax.asp", "afGetWorkData4")

    '合計金額を取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      SUM(W.金額)                   AS 合計金額表示内容_未締 "
    xSql = xSql & "    , SUM(W.締済金額)               AS 合計金額表示内容_発注締済 "
    xSql = xSql & "    , SUM(W.金額) + SUM(W.締済金額) AS 合計金額表示内容_合算金額  "
    xSql = xSql & xSql_From

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetWorkData4", xSql, xParameterList)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTable, "afGetWorkData(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apGokeiKingakuHyojinaiyo_MiShime         = xTempTable(0,0)  '合計金額表示内容_未締
        apGokeiKingakuHyojinaiyo_HatchuShimeZumi = xTempTable(1,0)  '合計金額表示内容_発注締済
        apGokeiKingakuHyojinaiyo_GassanKingaku   = xTempTable(2,0)  '合計金額表示内容_合算金額
		afGetWorkData = True
    Case SQL_DATA_NONE
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
    Case Else
        'SQL_NG
		apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : asCreateHtml_Meisai_Search()
'*  機能概要    : 検索処理結果HTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.8.29 商品情報表示レイヤーを利用 by 末永
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 14.12.17 IE8で100件表示後のページ遷移がエラーとなる現象を回避 by 田坂
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 19.6.18  No.19_007 イートアンド新受発注対応 by 松尾
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
    'MNT_発注表示項目.項目IDの値
    Const CON_OBSETTEI              = 1
    Const CON_TEKIYO                = 2
    Const CON_SHOKUZAICD            = 3
    Const CON_SHOKUZAIMEI           = 4
    Const CON_NOHIMBI               = 5
    Const CON_HAISOPATTERNCD        = 6
    Const CON_HAISOPATTERN          = 7
    Const CON_HATCHURYO             = 8
    Const CON_HATCHUSHIMEZUMIRYO    = 9
    Const CON_GOKEIHATCHURYO        = 10
    Const CON_HATCHUTANICD          = 11
    Const CON_HATCHUTANI            = 12
    Const CON_IRISU                 = 13
    Const CON_TANKA                 = 14
    Const CON_HATCHUTANKA           = 15
    Const CON_KINGAKU               = 16
    Const CON_ZENSHUJISSEKI         = 17
    Const CON_ZENKAIHATCHUBI        = 18
    Const CON_ZENKAIJISSEKI         = 19
    Const CON_SHIIRESAKICD          = 20
    Const CON_SHIIRESAKIMEI         = 21
    Const CON_DAIBUNRUICD           = 22
    Const CON_DAIBUNRUIMEI          = 23
    Const CON_CHUBUNRUICD           = 24
    Const CON_CHUBUNRUIMEI          = 25
    Const CON_TANICD                = 26
    Const CON_TANIMEI               = 27
    Const CON_JIDOUKEISANBUN        = 28    '自動計算分
    Const CON_TANAOROSHISU          = 29    '棚卸数
    Const CON_HATCHUMETHOD          = 30    '発注方法
    Const CON_HATCHUTEN             = 31    '発注点
    Const CON_TEKISEIZAIKO          = 32    '適正在庫
    Const CON_TEIRYOSU              = 33    '定量数
    Const CON_LOGICALZAIKO          = 76    '発注当日理論在庫

    'インデックス
    Dim xIdx_X  '横軸
    Dim xIdx_Y  '縦軸
	Dim xIdx_X_Bumon

    '【明細用変数】
    Dim xClassMeisaiHeader          'クラス(ヘッダー)(td)
    Dim xClassMeisaiHeader_span     'クラス(ヘッダー)(span)
    Dim xIdkMeisaiHeader_span       'クラス(ヘッダー)(id)
    Dim xClassMeisai                'クラス(明細)
    Dim xControl                    'コントロール
    Dim xClassRowColor              '明細1行の色
    Dim xStyleRowColor              '明細1行の色(IE8で背景色が出ない対策)
    Dim xBeforeShokuzaiCD           '1つ前の食材CD
    Dim xShokuzaiBackColor          '食材の背景色

    '【▼ボタン用】
    Dim xDisplayDetailAreaFlag      'True：▼ボタン押下時に表示する、False：ヘッダ部に表示する
    Dim xDetailAreaHeader           '▼ボタン押下時に表示する項目の項目名
    Dim xDetailAreaValue            '▼ボタン押下時に表示する項目の値
    Dim xDetailAreaHtml             '▼ボタン押下時に表示するHTML

    '【表示＆hiddenで使う項目】
    Dim xNohimbi                    '納品日
    Dim xShokuzaiCD                 '食材CD
    Dim xShiiresakiCD               '仕入先CD
    Dim xHaisoBumonCD               '配送部門CD
    Dim xHaisoPatternCD             '配送パターンCD
    Dim xHatchuTanka                '発注単価
    Dim xKingaku                    '金額
    Dim xIrisu                      '入数
    Dim xValue                      '数値の編集用
    Dim xHatchuTanniAmount          '発注単位の数量（自動計算分、発注定量表示時に使用）
    Dim xHacchuryoName              '発注量名

	Call csMonitorLog("meisai_ajax.asp", "asCreateHtml_Meisai_Search")

    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
<div id='idFixedAreaMeisai' class="FixedAreaMeisai"><!--固定エリア開始-->
<table style="table-layout:fixed;">
<tr>
<td id='idtdMeisaiTop1' style='background-color:White'>
<br />
<%Else%>
<div>
<%End If%>
 <%If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_ADDITIONAL Then %>
    <table>
    <tr>
        <td>
            <div class="TuikaHatchuLabel" style="height:auto; width:220px;vertical-align:text-bottom; text-align:center;" nowrap>
                即受け追加発注入力中
            </div>
        </td>
    <%If cfRequestToCLng(("intZenBumonFlag"),0) = 0 And apHatchuCommentHyojiFlag Then 
        '部門指定 And 発注ｺﾒﾝﾄ使用可の仕入先への発注→発注コメント入力可%>
        <td style ="width:150px;" class="cell_right">
            <img src="<% = G_CON_IMG_BTN_INPUT_HACCHU_COMMENT %>" id="imgCommentInput" class="img_button" alt="発注コメント入力" title="発注コメント入力"
             onclick="asDisplayLayer_Comment();" />
         </td>
    <%End If %>
    </tr>
    </table>
<%End If %>
<%If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
    <table style="width:98%;">
        <tr>
            <%If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then%>
                <td class="BoldRed">
                    ◆発注入力量・発注締済量ともに０であった食材には、前週発注実績を表示しています。
                </td>
            <%ElseIf apintHatchuAmountPatternCD <> 0 Then%>
                <td class="BoldRed">
                    ◆発注点数量パターン「<%=apstrHatchuAmountPatternName %>」で自動計算した発注量を表示しています。
                </td>
            <%End If%>
            <%If apGokeiKingakuHyojinaiyo_GassanKingaku_DisplayFlag Or apGokeiKingakuHyojinaiyo_HatchuShimeZumi_DisplayFlag Or apGokeiKingakuHyojinaiyo_MiShime_DisplayFlag Then%>
                <td class="cell_right" nowrap>
                    <span class="OrderTotalAmount_Message">※現在表示されている<%=apintRcdCount%>件の食材が対象となります。</span>
                </td>
            <%End If%>
        </tr>
        <tr>
            <td class="cell_right" colspan="2" nowrap>
                <span class="OrderTotalAmount">
                    <%If apGokeiKingakuHyojinaiyo_MiShime_DisplayFlag Then%>
                        発注合計金額：<span id='idGoukeiKingaku'><%=FormatNumber(apGokeiKingakuHyojinaiyo_MiShime, 0, -1, 0, -1)%></span> 円
                    <%End If%>
                    <%If apGokeiKingakuHyojinaiyo_HatchuShimeZumi_DisplayFlag Then%>
                        　　発注締済合計金額：<%=FormatNumber(apGokeiKingakuHyojinaiyo_HatchuShimeZumi, 0, -1, 0, -1)%> 円
                    <%End If%>
                    <%If apGokeiKingakuHyojinaiyo_GassanKingaku_DisplayFlag Then%>
                        　　発注/締済合計金額：<span id='idGassanKingaku'></span> 円
                    <%End If%>

                    <input type="hidden" id="hidGokeiKingaku" value='<%=apGokeiKingakuHyojinaiyo_MiShime%>' />
                    <input type="hidden" id="hidPageGokeiKingaku" />
                    <input type="hidden" id="hidHidePageGokeiKingaku" />
                    <input type="hidden" id="hidShimeZumiGokeiKingaku" value='<%=apGokeiKingakuHyojinaiyo_HatchuShimeZumi%>' />
                </span>
            </td>
        </tr>
    </table>
<%Else%>
    <%If CLng(Request("intZenshuJissekiHyojiKubun")) = 1 And apintHatchuAmountPatternCD = 0 Then%>
        <span class="BoldRed">◆発注入力量・発注締済量ともに０であった食材には、前週発注実績を表示しています。</span>
    <%ElseIf apintHatchuAmountPatternCD <> 0 Then%>
        <span class="BoldRed">◆発注点数量パターン「<%=apstrHatchuAmountPatternName %>」で自動計算した発注量を表示しています。</span>
    <%End If%>
<%End If%>
<%
'--------------------------------------------------
' ページ遷移部
'--------------------------------------------------
	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx

	xMaxCount     = Request("intMeisai_MaxCount")
	xSearchResult = apintMeisai_SqlResult
	
	' 現在ページ
	xPage = aplngRcdNumber/xMaxCount + 1
	' 総ページ数
	xPageMax = (apintRcdCount + xMaxCount - 1) \ xMaxCount
	' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
    <div id="divMeisaiPageButtons">
	    <table>
	        <tr>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			         onclick="asPageMove_Meisai(this);" />
		        </td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			         onclick="asPageMove_Meisai(this);" />
		        </td>
		        <td width="140px" class="cell_right">
                    <select id="selMeisai_Page" class="selNum4" style="vertical-align:middle;">
			        <%	For xIdx = 1 To xPageMax %>
				        <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			        <%	Next %>
			        </select>
			        /<% = xPageMax %>ページ
		        </td>
		        <td width="60px" class="cell_left">
			        （<%=apintRcdCount%>件）
		        </td>
		        <td width="45px">
                    <%If xVisibleBtnNext = "visible" Then%>
			            <a href="#" id="imgMeisai_PageNext" onclick="asPageMove_Meisai(this);"><img id="idMeisai_PageNext" src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" /></a>
                    <%Else%>
			            <img id="idMeisai_PageNext" src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" />
                    <%End If%>
		        </td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			         onclick="asPageMove_Meisai(this);" />
		        </td>
		        <td width="250px" class="cell_right">
			        表示件数
			        <select id="selMeisai_MaxCount" class="selNum3">
			        <% For xIdx = 0 To UBound(aparrMaxCount) %>
				        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			        <% Next %>
			        </select>
			        件
		        </td>
                <td></td>
                <td class="cell_right">
                    <span class="BoldRed">　＊</span>マークは未更新を表しています。
                </td>
            <%If apintHatchuAmountPatternCD <> 0 Then %>
                <% If apintHatchuSupportCalculateKubun = 0 Then %>
                    <td width="250px" class="cell_right">
                        <span class="TanaoroshiDate">棚卸日：<%=apstrTanaoroshiDate %></span>
                    </td>
                <%Else%>
                    <td width="250px" class="cell_right">
                        <span class="UriageShukkoDate">最終売上出庫日：<%=apstrUriageShukkoDate %></span>
                    </td>
                <%End If%>
            <%End If%>
	        </tr>
	    </table>
	    <input type="hidden" id="hidMeisai_Page"          value="<% = xPage %>" />
	    <input type="hidden" id="hidMeisai_MaxCount"      value="<% = xMaxCount %>" />
	    <input type="hidden" id="hidMeisai_RcdNumber"     value="<% = aplngRcdNumber %>" />
	    <input type="hidden" id="hidMeisai_PageMax"       value="<% = xPageMax %>" />
    </div>
    <%If apObSettei_DisplayFlag And (apObSetteiKubun = P_CON_OBSETTEI_HIDE) Then%>
        <div>
            <span class="BoldRed">業態発注分類のオーダーブックからは削除できません。</span>
        </div>
    <%End If%>

</td>
<td id='idtdMeisaiTop2' style='background-color:White'></td>
</tr>
</table>
<%Else%>
    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
        <br />
    <%End If %>
    <span class="BoldRed">　＊</span>マークは未更新を表しています。
    <%If apintHatchuAmountPatternCD <> 0 Then %>
        <% If apintHatchuSupportCalculateKubun = 0 Then %>
            <span class="TanaoroshiDate"style="margin-left:100px">棚卸日:<%=apstrTanaoroshiDate %></span>
        <% Else %>
            <span class="UriageShukkoDate"style="margin-left:100px">最終売上出庫日:<%=apstrUriageShukkoDate %></span>
        <% End If %>
    <%End If%>
<%End If%>
    <!--更新結果の分母用-->
    <input type="hidden" id='idSearchResultCount' value='<%=apintRcdCount * (Ubound(apZenBumonTable,2) + 1)%>'/>
    <!--発注支援関連項目-->
    <input type="hidden" id='hidHatchuAmountPatternCD' value='<%=apintHatchuAmountPatternCD %>'/>
    <input type="hidden" id='hidHatchuAmountPatternName' value='<%=apstrHatchuAmountPatternName %>'/>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
If apblnAllBumon_Tab Then%>
    <table id='idMeisaiHeader' class="tbl_radius tbl_shadow tbl_border widthAdjustment" style="filter:progid:DXImageTransform.Microsoft.Gradient(Enabled=1,GradientType=0,StartColorStr=#4169E1,EndColorStr=#0000FF);">
<%Else%>
    <table id='idMeisaiHeader' class="tbl_radius tbl_shadow tbl_border widthAdjustment" style="table-layout:fixed;filter:progid:DXImageTransform.Microsoft.Gradient(Enabled=1,GradientType=0,StartColorStr=#4169E1,EndColorStr=#0000FF);">
<%End If%>
<!--明細ヘッダ-->
    <thead>
        <tr>
            <%For xIdx_X = 0 To Ubound(aparrHatchuHyojiKomoku,2)
                xClassMeisaiHeader       = ""    'クラス(ヘッダー)(td)
                xClassMeisaiHeader_span  = ""    'クラス(ヘッダー)(span)
                xIdkMeisaiHeader_span    = ""    'クラス(ヘッダー)(id)
                xDisplayDetailAreaFlag = False '

                If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                    'PC版の場合
                    If aparrHatchuHyojiKomoku(2,xIdx_X) <> "0" Then
                        '項目説明divIDに設定が存在する場合(MNT_発注表示項目.項目説明divIDのDefault値="0")、項目説明リンクを設定する
                        xClassMeisaiHeader_span   = "spanDescriptionLink"
                        xIdkMeisaiHeader_span     = aparrHatchuHyojiKomoku(2,xIdx_X)
                    End If
                End If

                Select Case CLng(aparrHatchuHyojiKomoku(0,xIdx_X))
                Case CON_OBSETTEI           'OB設定
                    If apObSettei_DisplayFlag And (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                        xClassMeisaiHeader = "OBSETTEI_Width"
                    End If
                Case CON_TEKIYO             '摘要
                    If apTekiyo_DisplayFlag And (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                        'M_摘要管理が存在する場合のみ表示
                        xClassMeisaiHeader = "TEKIYO_Width"
                    End If
                Case CON_SHOKUZAICD         '食材コード
                    xClassMeisaiHeader = "SHOKUZAICD_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_SHOKUZAIMEI        '食材名
                    Select Case cfGetDeviceTypeWithoutOS()
                    Case G_CON_DEVICE_TABLET
                        xClassMeisaiHeader = "SHOKUZAIMEI_Width_Tablet"
                    Case Else
                        xClassMeisaiHeader = "SHOKUZAIMEI_Width"
                    End Select
                Case CON_NOHIMBI            '納品日
                    Select Case cfGetDeviceTypeWithoutOS()
                    Case G_CON_DEVICE_TABLET
                        xClassMeisaiHeader = "NOHIMBI_Width_Tablet"
                    Case Else
                        xClassMeisaiHeader = "NOHIMBI_Width"
                    End Select
                    Dim xNohimbiForSmartPhoneHeader
                    xNohimbiForSmartPhoneHeader = aparrHatchuHyojiKomoku(1,xIdx_X)
                Case CON_HAISOPATTERNCD     '配送パターンCD
                    xClassMeisaiHeader = "HAISOPATTERNCD_Width"
                Case CON_HAISOPATTERN       '配送パターン名称
                    Select Case cfGetDeviceTypeWithoutOS()
                    Case G_CON_DEVICE_TABLET
                        xClassMeisaiHeader = "HAISOPATTERN_Width_Tablet"
                    Case Else
                        xClassMeisaiHeader = "HAISOPATTERN_Width"
                    End Select
                Case CON_HATCHURYO          '発注量
                    Select Case cfGetDeviceTypeWithoutOS()
                    Case G_CON_DEVICE_PC
                        xClassMeisaiHeader = "HATCHURYO_Width"
                    Case G_CON_DEVICE_TABLET
                        xClassMeisaiHeader = "HATCHURYO_Width_Tablet"
                    Case G_CON_DEVICE_SMARTPHONE
                        xClassMeisaiHeader = "HATCHURYO_Width"
                    End Select
                    xHacchuryoName = aparrHatchuHyojiKomoku(1,xIdx_X)
                Case CON_HATCHUSHIMEZUMIRYO '発注締済量
                    Select Case cfGetDeviceTypeWithoutOS()
                    Case G_CON_DEVICE_TABLET
                        xClassMeisaiHeader = "HATCHUSHIMEZUMIRYO_Width_Tablet"
                    Case Else
                        xClassMeisaiHeader = "HATCHUSHIMEZUMIRYO_Width"
                    End Select
                    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then
                        xDisplayDetailAreaFlag = True
                    End If
                Case CON_GOKEIHATCHURYO     '合計発注量
                    xClassMeisaiHeader = "GOKEIHATCHURYO_Width"
                    If Not apblnAllBumon_Tab Then
                        xDisplayDetailAreaFlag = True
                    End If
                Case CON_HATCHUTANICD       '発注単位CD
                    xClassMeisaiHeader = "HATCHUTANICD_Width"
                Case CON_HATCHUTANI         '発注単位
                    Select Case cfGetDeviceTypeWithoutOS()
                    Case G_CON_DEVICE_TABLET
                        xClassMeisaiHeader = "HATCHUTANI_Width_Tablet"
                    Case Else
                        xClassMeisaiHeader = "HATCHUTANI_Width"
                    End Select
                    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then
                        xDisplayDetailAreaFlag = True
                    End If
                Case CON_IRISU              '入数
                    xClassMeisaiHeader = "IRISU_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_TANKA              '単価
                    xClassMeisaiHeader = "TANKA_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_HATCHUTANKA        '発注単価
                    xClassMeisaiHeader = "HATCHUTANKA_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_KINGAKU            '金額
                    xClassMeisaiHeader = "KINGAKU_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_ZENSHUJISSEKI      '前週実績
                    xClassMeisaiHeader = "ZENSHUJISSEKI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_ZENKAIHATCHUBI     '前回発注日
                    xClassMeisaiHeader = "ZENKAIHATCHUBI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_ZENKAIJISSEKI      '前回実績
                    xClassMeisaiHeader = "ZENKAIJISSEKI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_SHIIRESAKICD       '仕入先CD
                    xClassMeisaiHeader = "SHIIRESAKICD_Width"
                Case CON_SHIIRESAKIMEI      '仕入先名
                    xClassMeisaiHeader = "SHIIRESAKIMEI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_DAIBUNRUICD        '大分類CD
                    xClassMeisaiHeader = "DAIBUNRUICD_Width"
                Case CON_DAIBUNRUIMEI       '大分類名
                    xClassMeisaiHeader = "DAIBUNRUIMEI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_CHUBUNRUICD        '中分類CD
                    xClassMeisaiHeader = "CHUBUNRUICD_Width"
                Case CON_CHUBUNRUIMEI       '中分類名
                    xClassMeisaiHeader = "CHUBUNRUIMEI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_TANICD             '単位CD
                    xClassMeisaiHeader = "TANICD_Width"
                Case CON_TANIMEI            '単位名
                    xClassMeisaiHeader = "TANIMEI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_JIDOUKEISANBUN     '自動計算分
                    xClassMeisaiHeader = "JIDOUKEISANBUN_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_TANAOROSHISU       '棚卸数
                    xClassMeisaiHeader = "TANAOROSHISU_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_HATCHUMETHOD       '発注方法
                    xClassMeisaiHeader = "HATCHUMETHOD_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_HATCHUTEN          '発注点
                    xClassMeisaiHeader = "HATCHUTEN_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_TEKISEIZAIKO       '適正在庫
                    xClassMeisaiHeader = "TEKISEIZAIKO_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_TEIRYOSU           '定量数
                    xClassMeisaiHeader = "TEIRYOSU_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_LOGICALZAIKO       '発注当日理論在庫
                    xClassMeisaiHeader = "LOGICALZAIKO_Width"
                    xDisplayDetailAreaFlag = True
                End Select%>

                <%If Len(xClassMeisaiHeader) _
                     And Not(apblnAllBumon_Tab And (CLng(aparrHatchuHyojiKomoku(0,xIdx_X)) = CON_HATCHURYO Or CLng(aparrHatchuHyojiKomoku(0,xIdx_X)) = CON_HATCHUTANI)) Then%>
                    <%If xDisplayDetailAreaFlag And (Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                        '詳細エリアに表示する項目を配列に保持
                        If IsArray(xDetailAreaHeader) Then
                            Redim Preserve xDetailAreaHeader(Ubound(xDetailAreaHeader)+1)
                        Else
                            Redim xDetailAreaHeader(0)
                        End If
                        xDetailAreaHeader(Ubound(xDetailAreaHeader)) = aparrHatchuHyojiKomoku(1,xIdx_X)
                    Else
                        If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then%>
	                        <th class="sub_cell_header cell_center <%=xClassMeisaiHeader%>">
                                <span class='<%=xClassMeisaiHeader_span%>' id='<%=xIdkMeisaiHeader_span%>'><%=aparrHatchuHyojiKomoku(1,xIdx_X) %></span>
	                        </th>
                        <%End If%>
                    <%End If%>
                <%End If%>
                <%Select Case cfGetDeviceTypeWithoutOS()
                    Case G_CON_DEVICE_PC
                        If Request("intZenBumonFlag") = 1 And CLng(aparrHatchuHyojiKomoku(0,XIdx_X)) = CON_SHOKUZAIMEI Then%>
                            <!--全部門モードかつ食材名称表示時、全部門モード時出力項目を表示する-->
                            <th class="sub_cell_header cell_center GOKEIHATCHURYO_Width">
                                <span class='' id='Span1'>合計発注量</span>
                            </th>
                            <%For xIdx = 0 To Ubound(apZenBumonTable,2)%>
                                <th class="sub_cell_header cell_center HATCHURYO_Width" style="word-break: break-all;">
                                    <span class='' id='Span2'><%=apZenBumonTable(1,xIdx)%></span>
                                </th>
                            <%Next%>
                            <th class="sub_cell_header cell_center HATCHUSHIMEZUMIRYO_Width">
                                <span class='' id='Span3'>合計発注締済量</span>
                            </th>
                        <%
                        End If
		            Case G_CON_DEVICE_TABLET
                        If Request("intZenBumonFlag") = 1 And CLng(aparrHatchuHyojiKomoku(0,XIdx_X)) = CON_SHOKUZAIMEI Then%>
		                    <!--全部門モードかつ食材名称表示時、全部門モード時出力項目を表示する-->
			                <th class="sub_cell_header cell_center GOKEIHATCHURYO_Width">
		                        <span class='' id='Span1'>合計発注量</span>
			                </th>
			                <th class="sub_cell_header cell_center HATCHUSHIMEZUMIRYO_Width">
		                        <span class='' id='Span3'>合計発注締済量</span>
			                </th>
                        <%
                        End If
		        End Select%>
            <% 
            Next 'xIdx_X%>
        </tr>
    </thead>
    </table>
</div><!--固定エリア終了-->
    
<%If apblnAllBumon_Tab Then%>
    <table class="widthAdjustment" style="table-layout:fixed;overflow: auto;" id='idMeisaiTable'>
<%Else%>
    <table class="tbl_radius tbl_shadow tbl_border widthAdjustment" style="table-layout:fixed;overflow: auto;" id='idMeisaiTable'>
<%End If%>
<!--明細-->
    <tbody id='idMeisaitbody'>
        <%xClassRowColor = "cell_field_odd"%>
        <%For xIdx_Y = 0 To UBound(aparrMeisaiData,2)%>
            <tr>
            <%
            If apblnAllBumon_Tab Then%>
            <td>
                <table class="tbl_radius tbl_shadow tbl_border widthAdjustment">
                <tr>
            <%
            End If
                For xIdx_X = 0 To Ubound(aparrHatchuHyojiKomoku,2)
                    xClassMeisai = ""
                    xControl = ""
                    xValue = ""
                    xShokuzaiBackColor = ""
                    xDisplayDetailAreaFlag = False

                    'DB登録用
                    xNohimbi        = aparrMeisaiData(2,XIdx_Y)     '納品日
                    xShokuzaiCD     = aparrMeisaiData(20,XIdx_Y)    '食材CD
                    xShiiresakiCD   = aparrMeisaiData(28,XIdx_Y)    '仕入先CD
                    xHaisoBumonCD   = aparrMeisaiData(29,XIdx_Y)    '配送部門CD
                    xHaisoPatternCD = aparrMeisaiData(37,XIdx_Y)    '配送パターンCD

                    '合計金額計算用
                    xHatchuTanka    = aparrMeisaiData(11,XIdx_Y)    '発注単価
                    xKingaku        = aparrMeisaiData(12,XIdx_Y)    '金額
                    
                    '発注単位の発注定量数と自動計算分表示用
                    xIrisu          = cfTryCLng(aparrMeisaiData(9,XIdx_Y),0)  '入数
                    xHatchuTanniAmount = 0

                    Select Case CLng(aparrHatchuHyojiKomoku(0,XIdx_X))
                    Case CON_OBSETTEI                           'OB設定
                        If apObSettei_DisplayFlag And (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                            xClassMeisai = "OBSETTEI_Meisai OBSETTEI_Width"
                            Select Case apObSetteiKubun
                            Case P_CON_OBSETTEI_HIDE
                            Case P_CON_OBSETTEI_ADD
                                xControl = "<img src=" & G_CON_IMG_BTN_SUB_ADD & " alt='追加' class='img_button orderbook_add'/>"
                            Case P_CON_OBSETTEI_DELETE
                                If IsDispDeleteOrderBook(xShokuzaiCD) Then
                                    xControl = "<img src=" & G_CON_IMG_BTN_SUB_DELETE2 & " alt='削除' class='img_button orderbook_delete'/>"
                                Else
                                    xControl = "<img src=" & G_CON_IMG_BTN_SUB_DELETE2 & " alt='削除' class='img_button orderbook_delete nodisp'/>"
                                End If
                            Case P_CON_OBSETTEI_SETTING
                                xControl = "<img src=" & G_CON_IMG_BTN_SUB_SETTING & " alt='設定' class='img_button orderbook_setting'/>"
                            End Select
                        End If
                    Case CON_TEKIYO                             '摘要
                        If apTekiyo_DisplayFlag And (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                            'M_摘要管理が存在する場合のみ表示
                            xClassMeisai = "TEKIYO_Meisai TEKIYO_Width"
                            xControl = aparrMeisaiData(0,XIdx_Y)
                        End If
                    Case CON_SHOKUZAICD                         '食材CD
                        xClassMeisai = "SHOKUZAICD_Meisai SHOKUZAICD_Width"
                        xControl = xShokuzaiCD
                        xDisplayDetailAreaFlag = True
                    Case CON_SHOKUZAIMEI                        '食材名称
                        If ((apTekiyo_DisplayFlag And CLng(aparrMeisaiData(39,XIdx_Y)) <> 0) Or apShokuNoAnshin_DisplayFlag) And cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            '摘要or食の安心情報を表示の場合はリンク表示
                            xClassMeisai = "SHOKUZAIMEI_Meisai_link"
                        Else
                            '摘要and食の安心情報を非表示の場合はラベル表示
                            xClassMeisai = "SHOKUZAIMEI_Meisai"
                        End If

                        Select Case cfGetDeviceTypeWithoutOS()
                        Case G_CON_DEVICE_TABLET
                            xClassMeisai = xClassMeisai & " SHOKUZAIMEI_Width_Tablet"
                        Case Else
                            xClassMeisai = xClassMeisai & " SHOKUZAIMEI_Width"
                        End Select

                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            xClassMeisai = xClassMeisai & " clsShokuzaiMeisho clsShokuzaiLink"
                        End If

                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            xControl = aparrMeisaiData(1,XIdx_Y)
                        Else
                            'PC以外の場合は詳細表示ボタンを表示
                            xControl = "<table>"
                            xControl = xControl & "<tr>"
                            xControl = xControl & "<td>"
                            xControl = xControl & "<button class='disabledSwitchBtn'><font class='clsTriangle'>▼</font></button>"
                            xControl = xControl & "</td>"
                            xControl = xControl & "<td class='clsShokuzaiMeisho'>"
                            xControl = xControl & aparrMeisaiData(1,XIdx_Y)
                            xControl = xControl & "</td>"
                            xControl = xControl & "</tr>"
                            xControl = xControl & "</table>"
                            xControl = xControl & "<div class='clsDetail'></div>"
                        End If
                            
                        'オーダーブックで色指定されている場合、背景色を設定
                        If Len(aparrMeisaiData(36,XIdx_Y)) Then
                            xShokuzaiBackColor = "style='padding: 0px 5px 0px 5px;background:linear-gradient(to bottom, " & aparrMeisaiData(36,XIdx_Y) & ", " & aparrMeisaiData(36,XIdx_Y) & ");filter:"";' bgcolor=" & aparrMeisaiData(36,XIdx_Y)
                        End If
                    Case CON_NOHIMBI                            '納品日
                        xClassMeisai = "NOHIMBI_Meisai"
                        Select Case cfGetDeviceTypeWithoutOS()
                        Case G_CON_DEVICE_TABLET
                            xClassMeisai = xClassMeisai & " NOHIMBI_Width_Tablet"
                        Case Else
                            xClassMeisai = xClassMeisai & " NOHIMBI_Width"
                        End Select
                        xControl = Right(xNohimbi,5)
                    Case CON_HAISOPATTERNCD                     '配送パターンCD
                        xClassMeisai = "HAISOPATTERNCD_Meisai HAISOPATTERNCD_Width"
                    Case CON_HAISOPATTERN                       '配送パターン名称
                        xClassMeisai = "HAISOPATTERN_Meisai"
                        Select Case cfGetDeviceTypeWithoutOS()
                        Case G_CON_DEVICE_TABLET
                            xClassMeisai = xClassMeisai & " HAISOPATTERN_Width_Tablet"
                        Case Else
                            xClassMeisai = xClassMeisai & " HAISOPATTERN_Width"
                        End Select
                        xControl = aparrMeisaiData(3,XIdx_Y)
                    Case CON_HATCHURYO                          '発注量
                        Select Case cfGetDeviceTypeWithoutOS()
                        Case G_CON_DEVICE_PC
                            xClassMeisai = "HATCHURYO_Meisai HATCHURYO_Width"
                        Case G_CON_DEVICE_TABLET
                            xClassMeisai = "HATCHURYO_Meisai HATCHURYO_Width_Tablet"
                        Case G_CON_DEVICE_SMARTPHONE
                            xClassMeisai = "HATCHURYO_Meisai HATCHURYO_Width"
                        End Select
                        xControl = "<span id='idUpdateMark_X0_Y" & XIdx_Y & "' class='UpdateMark_0 BoldRed'>" & aparrMeisaiData(4,XIdx_Y) & "</span>"
                        If Not(cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET) Then
                            xControl = xControl & "<input type='text' id='idHatchuryo_X0_Y" & XIdx_Y & "' class='HATCHURYO_text txtNum8 clsBumonHatchuryo_0' maxlength='9' value='" & afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y)) & "'/>"
                        End If
                        xControl = xControl & "<input type='hidden' id='idKensakujiHatchuryo_X0_Y" & XIdx_Y & "' class='clsKensakujiHatchuryo_0' value='" & afDispKensakujiHatchuryo(aparrMeisaiData(24,XIdx_Y)) & "'/>"
                        Select Case cfGetDeviceTypeWithoutOS()
                            Case G_CON_DEVICE_TABLET
                                xControl = xControl & "<input type='button' id='btnMinus_X0_Y" & XIdx_Y & "'  class='btnMinus' style='background-color:lightgray;float:right;'  value='－' />"
                                xControl = xControl & "<input type='button' id='btnPlus_X0_Y" & XIdx_Y & "' class='btnPlus' style='background-color:lightgray;float:right;'  value='＋' />"
                                xControl = xControl & "<div id='lblHacchuAmount_X0_Y" & XIdx_Y & "'  class='numberArea' style='width: 68px;font-size:10pt;height:18px;float:right;'>" & afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y)) & "</div>"
                                xControl = xControl & "<input type='hidden' id='idHatchuryo_X0_Y" & XIdx_Y & "' class='HATCHURYO_text clsBumonHatchuryo_" & xIdx & "' value='" & afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y)) & "'/>"
                            Case G_CON_DEVICE_SMARTPHONE
                                xControl = xControl & "<input type='button' class='btnPlus' style='background-color:lightgray;'  value='＋' />"
                                xControl = xControl & "<input type='button' class='btnMinus' style='background-color:lightgray;'  value='－' />"
                        End Select
                        
                    Case CON_HATCHUSHIMEZUMIRYO                 '発注締済量
                        xClassMeisai = "HATCHUSHIMEZUMIRYO_Meisai"
                        Select Case cfGetDeviceTypeWithoutOS()
                        Case G_CON_DEVICE_TABLET
                            xClassMeisai = xClassMeisai & " HATCHUSHIMEZUMIRYO_Width_Tablet"
                        Case Else
                            xClassMeisai = xClassMeisai & " HATCHUSHIMEZUMIRYO_Width"
                        End Select
                        '値が0の時は空白表示
                        If cfTryCCur(aparrMeisaiData(6,XIdx_Y),0) = 0 Then
                            xValue = ""
                        Else
                            xValue = aparrMeisaiData(6,XIdx_Y)
                        End If
                        xControl = "<span id=""idHatchuShimeZumiRyo_Y" & XIdx_Y & """>" & xValue & "</span>"
                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then
                            xDisplayDetailAreaFlag = True
                        End If
                    Case CON_GOKEIHATCHURYO                     '合計発注量
                        xClassMeisai = "GOKEIHATCHURYO_Meisai GOKEIHATCHURYO_Width"
                        xControl = "<span id=""idcalcGokeiHatchuryo_Y" & XIdx_Y & """ class=""calcGokeiHatchuryo"">" & aparrMeisaiData(7,XIdx_Y) & "</span>"
                        If Not apblnAllBumon_Tab Then
                            xDisplayDetailAreaFlag = True
                        End If
                    Case CON_HATCHUTANICD                       '発注単位CD
                        xClassMeisai = "HATCHUTANICD_Meisai HATCHUTANICD_Width"
                    Case CON_HATCHUTANI                         '発注単位名称
                        xClassMeisai = "HATCHUTANI_Meisai"
                        Select Case cfGetDeviceTypeWithoutOS()
                        Case G_CON_DEVICE_TABLET
                            xClassMeisai = xClassMeisai & " HATCHUTANI_Width_Tablet"
                        Case Else
                            xClassMeisai = xClassMeisai & " HATCHUTANI_Width"
                        End Select
                        xControl = aparrMeisaiData(8,XIdx_Y)
                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then
                            xDisplayDetailAreaFlag = True
                        End If
                    Case CON_IRISU                              '入数
                        xClassMeisai = "IRISU_Meisai IRISU_Width"
                        xControl = aparrMeisaiData(9,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_TANKA                              '単価
                        xClassMeisai = "TANKA_Meisai TANKA_Width"
                        xControl = aparrMeisaiData(10,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_HATCHUTANKA                        '発注単価
                        xClassMeisai = "HATCHUTANKA_Meisai HATCHUTANKA_Width"
                        xControl = Fix((aparrMeisaiData(11,XIdx_Y)+0.005)*100)/100
                        xDisplayDetailAreaFlag = True
                    Case CON_KINGAKU                            '金額
                        xClassMeisai = "KINGAKU_Meisai KINGAKU_Width"
                        xControl = "<span id=""idcalcKingaku_Y" & XIdx_Y & """ class=""calcKingaku"">" & FormatNumber(cfTryCLng(aparrMeisaiData(12,XIdx_Y),0), 0, -1, 0, -1) & "</span>"
                        xDisplayDetailAreaFlag = True
                    Case CON_ZENSHUJISSEKI                      '前週実績
                        xClassMeisai = "ZENSHUJISSEKI_Meisai ZENSHUJISSEKI_Width"
                        '値が0の時は空白表示
                        If cfTryCCur(aparrMeisaiData(13,XIdx_Y),0) = 0 Then
                            xValue = ""
                        Else
                            xValue = aparrMeisaiData(13,XIdx_Y)
                        End If
                        xControl = xValue
                        xDisplayDetailAreaFlag = True
                    Case CON_ZENKAIHATCHUBI                     '前回発注日
                        xClassMeisai = "ZENKAIHATCHUBI_Meisai ZENKAIHATCHUBI_Width"
                        xControl = aparrMeisaiData(14,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_ZENKAIJISSEKI                      '前回実績
                        xClassMeisai = "ZENKAIJISSEKI_Meisai ZENKAIJISSEKI_Width"
                        '値が0の時は空白表示
                        If cfTryCCur(aparrMeisaiData(15,XIdx_Y),0) = 0 Then
                            xValue = ""
                        Else
                            xValue = aparrMeisaiData(15,XIdx_Y)
                        End If
                        xControl = xValue
                        xDisplayDetailAreaFlag = True
                    Case CON_SHIIRESAKICD                       '仕入先CD
                        xClassMeisai = "SHIIRESAKICD_Meisai SHIIRESAKICD_Width"
                    Case CON_SHIIRESAKIMEI                      '仕入先名称
                        xClassMeisai = "SHIIRESAKIMEI_Meisai SHIIRESAKIMEI_Width"
                        xControl = aparrMeisaiData(16,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_DAIBUNRUICD                        '大分類CD
                        xClassMeisai = "DAIBUNRUICD_Meisai DAIBUNRUICD_Width"
                    Case CON_DAIBUNRUIMEI                       '大分類名称
                        xClassMeisai = "DAIBUNRUIMEI_Meisai DAIBUNRUIMEI_Width"
                        xControl = aparrMeisaiData(17,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_CHUBUNRUICD                        '中分類CD
                        xClassMeisai = "CHUBUNRUICD_Meisai CHUBUNRUICD_Width"
                    Case CON_CHUBUNRUIMEI                       '中分類名称
                        xClassMeisai = "CHUBUNRUIMEI_Meisai CHUBUNRUIMEI_Width"
                        xControl = aparrMeisaiData(18,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_TANICD                             '単位CD
                        xClassMeisai = "TANICD_Meisai TANICD_Width"
                    Case CON_TANIMEI                            '単位名称
                        xClassMeisai = "TANIMEI_Meisai TANIMEI_Width"
                        xControl = aparrMeisaiData(19,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_JIDOUKEISANBUN     '自動計算分
                        xClassMeisai = "JIDOUKEISANBUN_Meisai JIDOUKEISANBUN_Width"
                        If cfTryCStr(aparrMeisaiData(42,XIdx_Y))="" or _
                           (cfTryCStr(aparrMeisaiData(41,XIdx_Y))="" and apintHatchuSupportCalculateKubun <> 1) or _
                           (cfTryCStr(aparrMeisaiData(46,XIdx_Y))="" and apintHatchuSupportCalculateKubun =  1) Then
                            '発注方法 or 棚卸数（在庫参照の場合は理論在庫数）が空白のとき、空白表示
                            xValue = ""
                        Else
                            xValue = cfTryCCur(aparrMeisaiData(40,XIdx_Y),0)
                            Select Case xIrisu
                            Case 0,1
                                '発注単位の数値は表示しない
                            Case Else
                                '入数<>1の場合は発注単位の数値も表示する(自動計算分<>0の場合のみ)
                                If xValue <> 0 Then
                                    xHatchuTanniAmount = xValue / xIrisu
                                    xHatchuTanniAmount = Round(xHatchuTanniAmount,1)
                                    xValue = xValue & "(" & xHatchuTanniAmount & ")"
                                End If
                            End Select
                        End If
                        xControl = xValue
                        xDisplayDetailAreaFlag = True
                    Case CON_TANAOROSHISU       '棚卸数
                        xClassMeisai = "TANAOROSHISU_Meisai TANAOROSHISU_Width"
                        xControl = aparrMeisaiData(41,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_HATCHUMETHOD       '発注方法
                        xClassMeisai = "HATCHUMETHOD_Meisai HATCHUMETHOD_Width"
                        xControl = cfTryCStr(aparrMeisaiData(42,XIdx_Y))
                        xDisplayDetailAreaFlag = True
                    Case CON_HATCHUTEN          '発注点(発注方法が空白の時は空白表示)
                        xClassMeisai = "HATCHUTEN_Meisai HATCHUTEN_Width"
                        xControl = cfIIf(cfTryCStr(aparrMeisaiData(42,XIdx_Y))="","",cfTryCCur(aparrMeisaiData(43,XIdx_Y),0))
                        xDisplayDetailAreaFlag = True
                    Case CON_TEKISEIZAIKO       '適正在庫(値が0の時は空白表示)
                        xClassMeisai = "TEKISEIZAIKO_Meisai TEKISEIZAIKO_Width"
                        xControl = cfIIf(cfTryCLng(aparrMeisaiData(44,XIdx_Y),0)=0,"",cfTryCLng(aparrMeisaiData(44,XIdx_Y),0))
                        xDisplayDetailAreaFlag = True
                    Case CON_TEIRYOSU           '定量数
                        xClassMeisai = "TEIRYOSU_Meisai TEIRYOSU_Width"
                        xValue = cfTryCLng(aparrMeisaiData(45,XIdx_Y),0)
                        If xValue=0 Then
                            '値が0の時は空白表示
                            xValue = ""
                        Else
                            Select Case xIrisu
                            Case 0,1
                                '発注単位の数値は表示しない
                            Case Else
                                '入数<>1の場合は発注単位の数値も表示する
                                xHatchuTanniAmount = xValue / xIrisu
                                xHatchuTanniAmount = Round(xHatchuTanniAmount,1)
                                xValue = xValue & "(" & xHatchuTanniAmount & ")"
                            End Select
                        End If
                        xControl = xValue
                        xDisplayDetailAreaFlag = True
                    Case CON_LOGICALZAIKO       '発注当日理論在庫
                        xClassMeisai = "LOGICALZAIKO_Meisai LOGICALZAIKO_Width"
                        xControl = aparrMeisaiData(46, XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    End Select

                    If Len(xClassMeisai) Then
                        If xDisplayDetailAreaFlag And (Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                            '詳細エリアに表示する項目を配列に保持
                            If IsArray(xDetailAreaValue) Then
                                Redim Preserve xDetailAreaValue(Ubound(xDetailAreaValue)+1)
                            Else
                                Redim xDetailAreaValue(0)
                            End If
                            xDetailAreaValue(Ubound(xDetailAreaValue)) = xControl
                        ElseIf Not(apblnAllBumon_Tab And (CLng(aparrHatchuHyojiKomoku(0,xIdx_X)) = CON_HATCHUTANI Or CLng(aparrHatchuHyojiKomoku(0,xIdx_X)) = CON_HATCHURYO)) Then
                            If xBeforeShokuzaiCD <> aparrMeisaiData(20,XIdx_Y) Then
                                '食材CDブレイク時に色を変える
                                If apblnAllBumon_Tab Then
                                    If xClassRowColor = "cell_field cell_height" Then
                                        xClassRowColor = "cell_field_odd cell_height"
                                        xStyleRowColor = ""
                                    Else
                                        xClassRowColor = "cell_field cell_height"
                                        xStyleRowColor = " style='background-color:#E6E6FA'" '一部の環境でIE8の場合、グラデーションが効かない場合がある対策
                                    End If
                                Else
                                    If xClassRowColor = "cell_field" Then
                                        xClassRowColor = "cell_field_odd"
                                        xStyleRowColor = ""
                                    Else
                                        xClassRowColor = "cell_field"
                                        xStyleRowColor = " style='background-color:#E6E6FA'" '一部の環境でIE8の場合、グラデーションが効かない場合がある対策
                                    End If
                                End If
                                xBeforeShokuzaiCD = aparrMeisaiData(20,XIdx_Y)
                            End If
                            If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then
                                If Len(xShokuzaiBackColor) Then
                                    'IE9のバグ対策 大量データを表示する場合、タグの間に半角スペースがあるとTableが崩れることがある
                                    'オーダーブックで食材に色が設定されている場合
                                    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                                        %><td class="<%= xClassMeisai & " " & xClassRowColor%>" & <%=xShokuzaiBackColor%>><%=xControl%></td><%
                                    Else
                                        %><td class="<%= xClassMeisai%>" & <%=xShokuzaiBackColor%>><%=xControl%></td><%
                                    End If
                                Else
                                %><td class="<%= xClassRowColor & " " & xClassMeisai%>" <%=xStyleRowColor%>><%=xControl%></td><%
                                End If
                            End If
                        End If

                        If Request("intZenBumonFlag") = 1 Then
                            If CLng(aparrHatchuHyojiKomoku(0,XIdx_X)) = CON_SHOKUZAIMEI Then
                                '全部門モード時、食材名の後ろに出力項目を表示する
                                '合計発注量
                                %><td class="<%= xClassRowColor & " GOKEIHATCHURYO_Meisai GOKEIHATCHURYO_Width"%>"><span id='idcalcGokeiHatchuryo_Y<%=XIdx_Y%>' class="calcGokeiHatchuryo"><%=aparrMeisaiData(7,XIdx_Y)%></span></td><%
                                If Not apblnAllBumon_Tab Then
                                    For xIdx = 0 To Ubound(apZenBumonTable,2) '部門ループ
                                        For xIdx_X_Bumon = 0 To Ubound(aparrMeisaiData_Zenbumon,2)
                                            '食材CDと配送パターンと部門CDが等しい場合、発注量をセットする
                                            If aparrMeisaiData(20,XIdx_Y) = aparrMeisaiData_Zenbumon(1,xIdx_X_Bumon) _
                                               And CLng(aparrMeisaiData(37,XIdx_Y)) = CLng(aparrMeisaiData_Zenbumon(6,xIdx_X_Bumon)) _
                                               And CLng(apZenBumonTable(0,xIdx)) = CLng(aparrMeisaiData_Zenbumon(0,xIdx_X_Bumon)) Then%>
<td class="<%= xClassRowColor & " HATCHURYO_Meisai HATCHURYO_Width"%>">
<span id='idUpdateMark_X<%=xIdx%>_Y<%=XIdx_Y%>' class='UpdateMark_<%=xIdx%> BoldRed'><%=aparrMeisaiData_Zenbumon(2,xIdx_X_Bumon)%></span>
<input type='text' id='idHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='HATCHURYO_text txtNum8 clsBumonHatchuryo_<%=xIdx%>' maxlength='9' value='<%=afDispHatchuryo(aparrMeisaiData_Zenbumon(2,xIdx_X_Bumon),aparrMeisaiData_Zenbumon(3,xIdx_X_Bumon))%>'/><!--部門別発注数量-->
<input type='hidden' id='idKensakujiHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsKensakujiHatchuryo_<%=xIdx%>' value='<%=afDispKensakujiHatchuryo(aparrMeisaiData_Zenbumon(5,xIdx_X_Bumon))%>'/><!--検索時発注数量(変更があったかの判断用)-->
<!--DB登録用部門毎のhidden項目-->
<input type=hidden id='idBeforeHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsBeforeHatchuryo_<%=xIdx%>'   value='<%=afDispHatchuryo(aparrMeisaiData_Zenbumon(2,xIdx_X_Bumon),aparrMeisaiData_Zenbumon(3,xIdx_X_Bumon))%>'/><!--編集前発注量-->
<input type=hidden id='idWorkUpdateFlag_X<%=xIdx%>_Y<%=XIdx_Y%>'  class='clshidWorkUpdateFlag_<%=xIdx%>' value='False'                                         /><!--ワーク更新対象フラグ-->
<input type=hidden id='idhidBumonCD_X<%=xIdx%>_Y<%=XIdx_Y%>'      class='clshidBumonCD_<%=xIdx%>'        value='<%=aparrMeisaiData_Zenbumon(0,xIdx_X_Bumon)%>' /><!--部門CD-->
</td><%
                                                    Exit For
                                            End If
                                        Next
                                    Next
                                End If
                                %><td class="<%= xClassRowColor & " HATCHUSHIMEZUMIRYO_Meisai HATCHUSHIMEZUMIRYO_Width"%>"><span id='idHatchuShimeZumiRyo_Y<%=XIdx_Y%>'><%=aparrMeisaiData(6,XIdx_Y)%></span><!--合計発注締済量--></td><%
                            End If
                        End If
                    End If
                Next 'xIdx_X

                If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                    xDetailAreaHtml = ""
                    xDetailAreaHtml = xDetailAreaHtml & "<table class=""SHOKUZAIMEI_Detail_Table"">"
                    If IsArray(xDetailAreaHeader) Then
                        For xIdx = 0 To Ubound(xDetailAreaHeader)
                            xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                            xDetailAreaHtml = xDetailAreaHtml & "<td>" & xDetailAreaHeader(xIdx) & "</td>"
                            xDetailAreaHtml = xDetailAreaHtml & "<td>：</td>"
                            xDetailAreaHtml = xDetailAreaHtml & "<td>" & xDetailAreaValue(xIdx) & "</td>"
                            xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                        Next
                    End If

                    xDetailAreaHtml = xDetailAreaHtml & "<tr><td>"
                    If ((apTekiyo_DisplayFlag And CLng(aparrMeisaiData(39,XIdx_Y)) <> 0) Or apShokuNoAnshin_DisplayFlag) Then
                        If ((CLng(aparrMeisaiData(39,XIdx_Y)) <> 0) And apShokuNoAnshin_DisplayFlag) Then
                            xDetailAreaHtml = xDetailAreaHtml & "<span class=""SHOKUZAIMEI_Meisai_link clsShokuzaiLink"">摘要入力/食の安心</span>"
                        ElseIf ((CLng(aparrMeisaiData(39,XIdx_Y)) <> 0) And Not apShokuNoAnshin_DisplayFlag) Then
                            xDetailAreaHtml = xDetailAreaHtml & "<span class=""SHOKUZAIMEI_Meisai_link clsShokuzaiLink"">摘要入力</span>"
                        ElseIf (Not (CLng(aparrMeisaiData(39,XIdx_Y)) <> 0) And apShokuNoAnshin_DisplayFlag) Then
                            xDetailAreaHtml = xDetailAreaHtml & "<span class=""SHOKUZAIMEI_Meisai_link clsShokuzaiLink"">食の安心</span>"
                        End If
                    Else
                        xDetailAreaHtml = xDetailAreaHtml & "<span class=""clsShokuzaiLink""></span>"
                    End If
                    xDetailAreaHtml = xDetailAreaHtml & "</td></tr>"

                    If apObSettei_DisplayFlag Then
                        xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                        Select Case apObSetteiKubun
                        Case P_CON_OBSETTEI_HIDE
                        Case P_CON_OBSETTEI_ADD
                            xDetailAreaHtml = xDetailAreaHtml & "<td><span class=""orderbook_add"">OB追加</span></td>"
                        Case P_CON_OBSETTEI_DELETE
                            xDetailAreaHtml = xDetailAreaHtml & "<td><span class=""orderbook_delete"">OB削除</span></td>"
                        Case P_CON_OBSETTEI_SETTING
                            If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then
                                xDetailAreaHtml = xDetailAreaHtml & "<td><span class=""orderbook_setting"">OB設定</span></td>"
                            End If
                        End Select

                        xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                    End If
                    xDetailAreaHtml = xDetailAreaHtml & "</table>"
                    xDetailAreaValue = Empty
                End If
                %>

                <!--スマホ明細部-->
                <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                    <div>
                    <%If Len(aparrMeisaiData(36,XIdx_Y)) Then %>
                        <table class="tbl_radius tbl_shadow" style='width:98%;background-color:<%=aparrMeisaiData(36,XIdx_Y)%>;'>
                    <%Else%>
                        <table class="tbl_radius tbl_shadow tbl_foodmeisai" style="width:98%;">
                    <%End If%>
                        <colgroup>
                            <col width="*">
                            <col width="50%">
                            <col width="*">
                        </colgroup>
                        <tr>
                            <td rowspan=2>
                                <button class='disabledSwitchBtn'><font class='clsTriangle'>▼</font></button>
                            </td>
                            <td rowspan=2 >
                                <span class='clsShokuzaiMeisho'><%=aparrMeisaiData(1,XIdx_Y)%></span>
                                <%
                                If cfTryCLng(aparrMeisaiData(9,XIdx_Y),1) <> 1 Then%>
                                    <span class='IRISU_Meisai_Smartphone'>(入数:<%=aparrMeisaiData(9,XIdx_Y)%>)</span>
                                <%End If%>
                            </td>
                            <td>
                                <span class='Meisai_Smartphone'>配送パターン:<%=aparrMeisaiData(3,XIdx_Y)%></span>
                            </td>
                        </tr>
                        <tr>
                            <td>
                                <span class='Meisai_Smartphone'><%=xNohimbiForSmartPhoneHeader%>:<%=Right(xNohimbi,5)%></span>
                            </td>
                        </tr>
                        <tr>
                            <td>
                            </td>
                            <td colspan=2>
                                <div class='clsDetail'></div>
                            </td>
                        </tr>
                        </table>
                        

                        <div class="right clearfix" style="padding-right:20px;">
                            <span id="idUpdateMark_X0_Y<%=XIdx_Y%>" class="UpdateMark_0 BoldRed" style="float:left;"><%=aparrMeisaiData(4,XIdx_Y)%></span>
                            <div id="lblHacchuAmount_X0_Y<%=XIdx_Y%>"  class="numberArea" style="float:left;width: 70px;font-size:9pt;height:18px;">
                                <%=afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y))%>
                            </div>
                            <input type="hidden" id="idHatchuryo_X0_Y<%=XIdx_Y%>" class="HATCHURYO_text clsBumonHatchuryo_0"
                             value="<%=afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y))%>" />
                            <input type="hidden" id="idKensakujiHatchuryo_X0_Y<%=XIdx_Y%>" class="clsKensakujiHatchuryo_0" value="<%=afDispKensakujiHatchuryo(aparrMeisaiData(24,XIdx_Y))%>"/>
                            <%If CBool(Request("blnDisplayButton")) Then %>
                                <input type="button" id="btnPlus_X0_Y<%=XIdx_Y%>" class="btnPlus" style="float:left;background-color:lightgray;"  value="＋" />
                                <input type="button" id="btnMinus_X0_Y<%=XIdx_Y%>" class="btnMinus" style="float:left;background-color:lightgray;"  value="－" />
                            <%End If%>
                        </div>
                    </div>
                <%End If%>
                
                <script type="text/javascript">
                <!--
                    $(function () {
                          $(".clsDetail").eq(<%=xIdx_Y%>).html('<%=xDetailAreaHtml%>');
                    })

                // -->
                </script>

                <!--DB登録用食材毎のhidden項目-->
                <input type=hidden id='idhidNohimbi_Y<%=xIdx_Y%>'           class='clshidNohimbi'            value='<%=xNohimbi%>'                  />  <!--納品日-->
                <input type=hidden id='idhidShokuzaiCD_Y<%=xIdx_Y%>'        class='clshidShokuzaiCD'         value='<%=xShokuzaiCD%>'               />  <!--食材CD-->
                <input type=hidden id='idhidShiiresakiCD_Y<%=xIdx_Y%>'      class='clshidShiiresakiCD'       value='<%=xShiiresakiCD%>'             />  <!--仕入先CD-->
                <input type=hidden id='idhidHaisoBumonCD_Y<%=xIdx_Y%>'      class='clshidHaisoBumonCD'       value='<%=xHaisoBumonCD%>'             />  <!--配送部門CD-->
                <input type=hidden id='idhidHaisoPatternCD_Y<%=xIdx_Y%>'    class='clshidHaisoPatternCD'     value='<%=xHaisoPatternCD%>'           />  <!--配送パターンCD-->
                <%If Request("intZenBumonFlag") = 0 Then%>
                    <!--DB登録用部門毎のhidden項目-->
                    <input type=hidden id='idBeforeHatchuryo_X0_Y<%=XIdx_Y%>'   class='clsBeforeHatchuryo_0'   value='<%=afDispHatchuryo(aparrMeisaiData(4,XIdx_Y),aparrMeisaiData(5,XIdx_Y))%>'/>         <!--編集前発注量-->
                    <input type=hidden id='idWorkUpdateFlag_X0_Y<%=XIdx_Y%>'    class='clshidWorkUpdateFlag_0' value='False'                        />  <!--ワーク更新対象フラグ-->
                    <input type=hidden id='idhidBumonCD_X0_Y<%=XIdx_Y%>'        class='clshidBumonCD_0'        value='<%=Request("intBumonCD")%>'   />  <!--部門CD-->
                <%End If%>

                <!--合計金額計算用のhidden項目-->
                <input type=hidden id='idhidHatchuTanka_Y<%=xIdx_Y%>'   class='clshidHatchuTanka'        value='<%=xHatchuTanka%>'              />  <!--発注単価-->
                <input type=hidden id='idhidKingaku_Y<%=xIdx_Y%>'       class='clshidKingaku'            value='<%=xKingaku%>'                  />  <!--金額-->

                <!--食材レイヤ表示用のhidden項目-->
                <input type=hidden class='clshidTekiyoKubun'        value='<%=aparrMeisaiData(39,XIdx_Y)%>'/>  <!--摘要区分-->
                <input type=hidden class='clshidGyoshaShokuzaiCD'   value='<%=aparrMeisaiData(21,XIdx_Y)%>'/>  <!--業者食材CD-->

                <!--発注量入力チェック用のhidden項目-->
                <input type=hidden id='idhidHatchuryoSeigensu_Y<%=xIdx_Y%>' class='clshidHatchuryoSeigensu'  value='<%=aparrMeisaiData(25,XIdx_Y)%>'/>  <!--発注量制限数-->
                <input type=hidden id='idhidShosuHatchu_Y<%=xIdx_Y%>'       class='clshidShosuHatchu'        value='<%=aparrMeisaiData(26,XIdx_Y)%>'/>  <!--小数発注-->
            <%
            If apblnAllBumon_Tab Then%>
                </tr>
                </table>
            </td>
            <%
            End If%>
            </tr>
            <%
            If apblnAllBumon_Tab Then%>
            <tr>
            <td>
                <table class="tbl_radius tbl_shadow tbl_border widthAdjustment">
                <tr>                
                   <!--全部門モード時、食材名の後ろに出力項目を表示する-->
                   <%If aparrMeisaiData(8,XIdx_Y) <> "" Then%>
                       <td class="<%= xClassRowColor & " HATCHUTANI_Width_Tablet_AllBumon"%> cell_center" rowspan="2">
                           <span id='idcalcHatchuTani_Y<%=XIdx_Y%>' class="calcHatchuTani"><%=aparrMeisaiData(8,XIdx_Y)%></span><!--発注単位-->
                        </td>
                    <%End If%>
                   <%For xIdx = 0 To Ubound(apZenBumonTable,2)%>
                        <td class="<%= xClassRowColor & " HATCHURYO_Meisai HATCHURYO_Width"%> cell_left">
                                <span class='' id='Span2'><%=apZenBumonTable(1,xIdx)%></span>
                        </td>
                   <%Next%>
                </tr>
                <tr>
                    <%
                    For xIdx = 0 To Ubound(apZenBumonTable,2) '部門ループ
                        For xIdx_X_Bumon = 0 To Ubound(aparrMeisaiData_Zenbumon,2)
                        '食材CDと配送パターンと部門CDが等しい場合、発注量をセットする
                            If aparrMeisaiData(20,XIdx_Y) = aparrMeisaiData_Zenbumon(1,xIdx_X_Bumon) _
                               And CLng(apZenBumonTable(0,xIdx)) = CLng(aparrMeisaiData_Zenbumon(0,xIdx_X_Bumon)) Then%>
                                <td class="<%= xClassRowColor & " HATCHURYO_Meisai HATCHURYO_Width "%> cell_right">
                                    <span id='idUpdateMark_X<%=xIdx%>_Y<%=XIdx_Y%>' class='UpdateMark_<%=xIdx%> BoldRed'><%=aparrMeisaiData_Zenbumon(2,xIdx_X_Bumon)%></span>
                                    <div id="lblHacchuAmount_X<%=xIdx%>_Y<%=XIdx_Y%>" class="numberArea" style="float:right; width:98px;height:18px;"><%=afDispHatchuryo(aparrMeisaiData_Zenbumon(2,xIdx_X_Bumon),aparrMeisaiData_Zenbumon(3,xIdx_X_Bumon))%></div>
                                    <!--部門別発注数量-->
                                    <input type="hidden" id="idHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>" class="HATCHURYO_text clsBumonHatchuryo_<%=xIdx%>"
                                           value="<%=afDispHatchuryo(aparrMeisaiData_Zenbumon(2,xIdx_X_Bumon),aparrMeisaiData_Zenbumon(3,xIdx_X_Bumon))%>" />
                                    <%'★保留　class:HATCHURYO_text、clsBumonHatchuryo_　5/22%>
                                    <!--検索時発注数量(変更があったかの判断用)-->
                                    <input type='hidden' id='idKensakujiHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsKensakujiHatchuryo_<%=xIdx%>' value='<%=afDispKensakujiHatchuryo(aparrMeisaiData_Zenbumon(5,xIdx_X_Bumon))%>'/>
                                    <!--DB登録用部門毎のhidden項目-->
                                    <input type=hidden id='idBeforeHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsBeforeHatchuryo_<%=xIdx%>'   value='<%=afDispHatchuryo(aparrMeisaiData_Zenbumon(2,xIdx_X_Bumon),aparrMeisaiData_Zenbumon(3,xIdx_X_Bumon))%>'/>         <!--編集前発注量-->
                                    <input type=hidden id='idWorkUpdateFlag_X<%=xIdx%>_Y<%=XIdx_Y%>'  class='clshidWorkUpdateFlag_<%=xIdx%>' value='False'                                         />  <!--ワーク更新対象フラグ-->
                                    <input type=hidden id='idhidBumonCD_X<%=xIdx%>_Y<%=XIdx_Y%>'      class='clshidBumonCD_<%=xIdx%>'        value='<%=aparrMeisaiData_Zenbumon(0,xIdx_X_Bumon)%>' />  <!--部門CD-->
                                </td>
                                <%Exit For
                            End If
                        Next
                  Next%>
                </tr>
                </table>
            </td>
            </tr>
            <%
            End If%>
        <% Next 'xIdx_Y%>
        </tbody>
    </table>


<%If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
<!--フッター-->
	<div id="footer">
	    <table height="100%" width="100%">
	    <tr>
	        <td width="5px">
	        </td>
	        <td width="100px" align="left">
	            <input type='button' id="imgMeisai_PagePrev" class='btnPageChange btnPageChangeColor' value='前のデータ' name='btnBack' onclick='asPageMove_Meisai(this);' style="visibility:<% = xVisibleBtnPrev %>;">
	        </td>
	        <td width="*" align="center">
	            <span class='PageNumber'><%=xPage%> / <%=xPageMax%></span>
	        </td>
	        <td width="100px" align="right">
	            <input type='button' id="imgMeisai_PageNext" class='btnPageChange btnPageChangeColor' value='次のデータ' name='btnNext' onclick='asPageMove_Meisai(this);' style="visibility:<% = xVisibleBtnNext %>;">
	        </td>
	        <td width="5px">
	        </td>
	    </tr>
	    </table>
	    <input type="hidden" id="hidMeisai_Page"          value="<% = xPage %>" />
	    <input type="hidden" id="hidMeisai_MaxCount"      value="<% = xMaxCount %>" />
	    <input type="hidden" id="hidMeisai_RcdNumber"     value="<% = aplngRcdNumber %>" />
	    <input type="hidden" id="hidMeisai_PageMax"       value="<% = xPageMax %>" />
	</div>
<%End If%>
<%'※IE8で『100件』検索した場合htmlが記述されない不具合があるため、hidden項目は<div>の中に記述する' %>
    <div>
    <!--食材レイヤ表示用のhidden項目-->
    <input type=hidden id='hidShokuNoAnshin_DisplayFlag'    value='<%=apShokuNoAnshin_DisplayFlag%>'/>              <!--食の安心情報表示フラグ-->
<%
    If Request("strHatchuBunruiMeisho") <> "" Then
        '食材名称をデコード
        Dim xTempHatchuBunruiMeisho
        xTempHatchuBunruiMeisho = cfRequestToCStrWithBASP("strHatchuBunruiMeisho", objBASP)
    End If
%>
    <!--オーダーブック用hidden項目-->
    <input type=hidden id='hidHatchuBunruiTempoGyotaiKubun'     value='<%=Request("intHatchuBunruiTempoGyotaiKubun")%>'/>       <!--発注分類店舗業態区分-->
    <input type=hidden id='hidHatchuBunruiOrderBookSeigyoKubun' value='<%=Request("intHatchuBunruiOrderBookSeigyoKubun")%>'/>   <!--発注分類オーダーブック制御区分-->
    <input type=hidden id='hidHatchuBunruiCD'                   value='<%=Request("intHatchuBunruiCD")%>'/>                     <!--発注分類CD-->
    <input type=hidden id='hidHatchuBunruiMeisho'               value='<%=xTempHatchuBunruiMeisho%>'/>                          <!--発注分類名称-->
    <input type=hidden id='hidDeletedShokuzaiCDCSV'             value='<%=Request("strDeletedShokuzaiCDCSV")%>'/>               <!--オーダーブック削除済食材CD-->

    <!--hidden項目-->
    <input type=hidden id='hidCreateDateTime'                   value='<%=apstrCreateDateTime%>' />                             <!--ワーク登録日時-->
    <input type=hidden id='hidMeisaiDataCount'                  value='<%=Ubound(aparrMeisaiData,2)+1%>' />                     <!--明細データ数-->
    <input type=hidden id='hidIsExistInputData'                 value='<%=apIsExistInputData%>' />                              <!--入力中データ有無-->
    <input type=hidden id='hidShoriMode'                        value='<%=Request("intShoriMode")%>' />                         <!--処理モード(検索・発注入力済検索)-->
    <input type=hidden id='hidZenshuJissekiHyojiKubun'          value='<%=Request("intZenshuJissekiHyojiKubun")%>' />           <!--前週実績表示区分-->
    <input type=hidden id='hidForZenbumonKingakuCheck' />                                                                       <!--全部門時の金額チェック用-->
    <input type=hidden id='hidZenBumonTableCount'                  value='<%=Ubound(apZenBumonTable,2)+1%>' />                  <!--タブレットテンキー用-->
    <input type=hidden id='hidHacchuryoName'                       value='<%=xHacchuryoName%>' />                               <!--タブレットテンキー用(発注量名)-->
    <input type=hidden id='hidBumonCD'                          value=<%cwStr(apBumonCD)%> />                                   <!--部門CD-->
    
    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
        <input type=hidden id='hidDisplayButton'                    value='<%=Request("blnDisplayButton")%>' />                 <!--入力補助-->
    <%End If%>
    </div>


<script type="text/javascript">
<!--
    $(function () {

        //発注量変更時
        var jIdx //インデックス(変更された行)
        <%For xIdx = 0 to Ubound(apZenBumonTable,2)%>
            $(".clsBumonHatchuryo_<%=xIdx%>").blur(function () {
                //インデックスをセット
                jIdx = $(".clsBumonHatchuryo_<%=xIdx%>").index(this);
                //発注量変更時の処理
                asProcessOfChengeAtTheTimeOfHatchuryo(jIdx,<%=xIdx%>);
	        });
        <%Next %>

        //発注量の一番上にセットフォーカス
        setTimeout(function () {
            $(".HATCHURYO_text").eq(0).focus();
        }, 0);

        //発注量キーダウン時処理
        $(".HATCHURYO_text").keydown(function (e) {
            if (cfIsKeyPressEnter(e)) {
                //Enter押下時
                var xIdx = $(".HATCHURYO_text").index(this);
                if (xIdx + 1 == $(".HATCHURYO_text").length) {
                    //一番下の発注量の場合
                    if ('<%=xVisibleBtnNext%>' == 'visible') {
                        //次のページボタンが表示されている場合
                        $(this).change();   //キーダウンをキャンセルするので強制的にchangeイベント発生
                        //次のページボタンへセットフォーカス
                        $(this).blur();
                        $("#imgMeisai_PageNext").focus();
                        return false;   //次のページボタンが実行されてしまうのでキーダウンをキャンセルする
                    }
                } else {
                    //次の発注量へセットフォーカス
                    $(this).blur();
                    $(".HATCHURYO_text").eq(xIdx + 1).focus();
                }
            }
        });

        //発注量セットフォーカス時処理(PC時のみ)
        <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
            $(".HATCHURYO_text").focus(function (e) {
                //選択状態にする
                $(this).select();
            });
        <%End If %>

        //項目説明レイヤ表示
        $(".spanDescriptionLink").click(function () {
            cfShowDescription(this, $(this).attr("id"));
        });

        $(".clsDetail").hide();

        $(".disabledSwitchBtn").click(function () {
            var xIdx = $(".disabledSwitchBtn").index(this);

            asOnClickTriangleIcon($(".clsTriangle").eq(xIdx), $(".clsDetail").eq(xIdx));

        });

    })

// -->
</script>
<%
End Sub

'************************************************************************
'*  関数名      : IsDispDeleteOrderBook
'*  機能概要    : オーダーブック削除ボタン表示判断
'*  引数        : vShokuzaiCD：食材CD
'*  戻り値      : True：表示する、False：表示しない
'*  備考        : 
'*  更新履歴    : Rev 14. 2.10 新規作成 by 田坂
'************************************************************************
Function IsDispDeleteOrderBook(vShokuzaiCD)
    Dim xarrDeletedShokuzaiCD
    Dim xIdx

    If CStr(Request("strDeletedShokuzaiCDCSV")) = "" Then
        IsDispDeleteOrderBook = True
        Exit Function
    End If

    xarrDeletedShokuzaiCD = Split(Request("strDeletedShokuzaiCDCSV"),",")
    
    For xIdx = 0 To Ubound(xarrDeletedShokuzaiCD)
        If vShokuzaiCD = xarrDeletedShokuzaiCD(xIdx) Then
            IsDispDeleteOrderBook = False
            Exit Function
        End If
    Next
    IsDispDeleteOrderBook = True

End Function

'************************************************************************
'*  関数名      : afPageMove
'*  機能概要    : ページ遷移処理
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : ページ遷移時、更新押下時に使用
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.10.16 発注実績項目更新処理のレスポンスアップ修正 by 田坂
'************************************************************************
Function afPageMove
    afPageMove = False

    '検索時の作成日時を引き継いでセット
    apstrCreateDateTime = Request("strCreateDateTime")

    '明細表示項目取得
    If Not afGetMeisaiHyojiKomoku() Then
        Exit Function
    End If

    '明細部の表示前処理
    If Not afPrepareDisplayMeisai() Then
        Exit Function
    End If

    'ワーク更新
    If Not afUpdateWH_HatchuNyuryokuKoshin2014() Then
        Exit Function
    End If

    'ワークデータ取得
    If Not afGetWorkData() Then
        Exit Function
    End If

    'HTML生成
    Call asCreateHtml_Meisai_Search()

    afPageMove = True
End Function

'************************************************************************
'*  関数名      : afUpdate
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.2.24  締時間設定無しチェックを廃止 by 鈴木
'************************************************************************
Function afUpdate()
    Dim xResultCode
    Dim xUpdateTargetData()
    Dim xIdx
    Dim xUpdateDateTime
    Dim xHatchubi
    
    afUpdate = False

	Call csMonitorLog("meisai_ajax.asp", "afUpdate")

    'アクションログ出力(更新開始)
    Call asPutUserActionLog_Update_Start()

    'ワーク更新
    If Not afUpdateWH_HatchuNyuryokuKoshin2014() Then
        Exit Function
    End If
    
    '発注日取得
    xHatchubi = apObjVbs_Order.cfGetHatchuSoteibi()
    If xHatchubi = "" Then
        apProcessingResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Exit Function
    End If
    
    '日付跨ぎチェック
    If Left(apObjVbs_Order.cfGetNowTimeOfKirikaeTime(Request("strCreateDateTime")),10) <> xHatchubi Then
        apProcessingResult = P_CON_AJAX_RESULT_UPDATE_DATE_PAST
        Exit Function
    End If
    
    '更新対象データ取得
    If Not afGetUpdateTargetData(xResultCode _
                                ,xUpdateTargetData _
                                ,Request("strCreateDateTime") _
                                ,Request("intTenpoCD") _
                                ,Request("intBumonCD")) Then
        Exit Function
    Else
        If xResultCode = SQL_DATA_NONE Then
            '更新対象データが無い場合は、処理を抜ける
            apProcessingResult = P_CON_AJAX_RESULT_UPDATE_NODATA
            Exit Function
        End If
    End If

    '発注入力ﾃﾞｰﾀの締時機を取得
    If Not afGetM_HatchuControl() Then
        apProcessingResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Exit Function
    End If

    Dim xShimeJikan         '締時間
    Dim xRinjiSetteiKubun   '臨時設定区分(ByRefの引数に必要)中身は使用していない
    Dim xCheckOKFlag        'チェックOKフラグ
    Dim xTempUpdateCount    '更新件数
    apUpdateResultCount = 0 '更新結果件数
    For xIdx = 0 To Ubound(xUpdateTargetData,2)
        xShimeJikan  = ""   '初期化
        xCheckOKFlag = True '初期化

        'アクションログ出力(更新処理対象)
        Call asPutUserActionLog_Update_Target(xUpdateTargetData(1,xIdx),xUpdateTargetData(2,xIdx),xUpdateTargetData(4,xIdx),xUpdateTargetData(5,xIdx))

        '更新日付をセットする
        xUpdateDateTime = cfSetDatetime()
        
        '発注締時間を取得する
        If CLng(xUpdateTargetData(1,xIdx)) <> 0 And CLng(xUpdateTargetData(2,xIdx)) = 0 Then
            '仕入先配送パターンの場合(仕入先CD <> 0 AND 配送部門CD = 0)
            If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then
                '◆通常発注の場合◆
                xShimeJikan = apObjVbs_Order.cfGetShiireShimeTime(Session("Wk_ComCd") _
                                                                 ,Request("intTenpoCD") _
                                                                 ,xUpdateTargetData(1,xIdx) _
                                                                 ,xUpdateTargetData(3,xIdx) _
                                                                 ,xUpdateTargetData(4,xIdx) _
                                                                 ,xHatchubi _
                                                                 ,xRinjiSetteiKubun)
            Else
                '◆即受追加発注の場合◆
                xShimeJikan = apObjVbs_Order.cfGetShiireShimeTime_Tuika(Session("Wk_ComCd") _
                                                                       ,Request("intTenpoCD") _
                                                                       ,xUpdateTargetData(1,xIdx) _
                                                                       ,xUpdateTargetData(3,xIdx) _
                                                                       ,xUpdateTargetData(4,xIdx) _
                                                                       ,xHatchubi _
                                                                       ,xRinjiSetteiKubun)
            End If
        Else
            '配送部門の場合
            If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then
                '◆通常発注の場合◆
                xShimeJikan = apObjVbs_Order.cfGetHaisoShimeTime(Session("Wk_ComCd") _
                                                              ,Request("intTenpoCD") _
                                                              ,xUpdateTargetData(2,xIdx) _
                                                              ,xUpdateTargetData(4,xIdx) _
                                                              ,xHatchubi _
                                                              ,xRinjiSetteiKubun)
            Else
                '◆即受追加発注の場合◆
                xShimeJikan = apObjVbs_Order.cfGetHaisoShimeTime_Tuika(Session("Wk_ComCd") _
                                                                      ,Request("intTenpoCD") _
                                                                      ,xUpdateTargetData(2,xIdx) _
                                                                      ,xUpdateTargetData(4,xIdx) _
                                                                      ,xHatchubi _
                                                                      ,xRinjiSetteiKubun)
            End If
        End If
        
        '発注締時間の取得結果に応じて処理を分岐
        Select Case xShimeJikan
            Case SQL_NG
                '締時間取得ＮＧ ⇒ 処理終了
                apProcessingResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                Exit Function
            
            Case ""
                '締時間設定無し ⇒ チェック不要
            
            Case Else
                '締時間設定有り ⇒ 締時間跨ぎチェックを行う
                If Not apObjVbs_Order.cfCheckShimeTimeOver(xShimeJikan _
                                                      ,Request("strCreateDateTime") _
                                                      ,xUpdateDateTime) Then
                    'アクションログ出力
                    Call asPutUserActionLog_Update_Check("締時間跨ぎチェック","NG")

                    'エラー配列に情報をセットし、次のループ処理へ
                    Call asSetErrorInformation(apCheckShimeTimeOver_Error _
                                                ,xUpdateTargetData(6,xIdx) _
                                                ,xUpdateTargetData(7,xIdx) _
                                                ,xUpdateTargetData(5,xIdx) _
                                                ,xShimeJikan _
                                                ,xUpdateTargetData(0,xIdx))
                    xCheckOKFlag = False
                End If
                'アクションログ出力
                Call asPutUserActionLog_Update_Check("締時間跨ぎチェック","OK")
                
        End Select
        
        
        If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then
            '◆通常発注の場合◆
            '(即受追加発注の場合はH_発注Fの未締のデータを更新することはないのでチェックしない) 
            
            '食材単位の締済みチェックを行う
            If xCheckOKFlag Then
                Select Case apObjVbs_Order.cfCheckShimeZumi(Request("strCreateDateTime") _
                                                           ,Request("intTenpoCD") _
                                                           ,Request("intBumonCD") _
                                                           ,Request("intZenBumonFlag") _
                                                           ,xUpdateTargetData(1,xIdx) _
                                                           ,xUpdateTargetData(2,xIdx) _
                                                           ,xUpdateTargetData(4,xIdx) _
                                                           ,xUpdateTargetData(5,xIdx) _
                                                           ,xUpdateDateTime)
                Case SQL_NG
                    apProcessingResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Exit Function
                Case 1  '締済みデータ有り
                    'アクションログ出力
                    Call asPutUserActionLog_Update_Check("締済みチェック","NG")

                    'エラー配列に情報をセットし、次のループ処理へ
                    Call asSetErrorInformation(apCheckShimeZumi_Error _
                                                ,xUpdateTargetData(6,xIdx) _
                                                ,xUpdateTargetData(7,xIdx) _
                                                ,xUpdateTargetData(5,xIdx) _
                                                ,xShimeJikan _
                                                ,xUpdateTargetData(0,xIdx))
                        xCheckOKFlag = False
                End Select
                'アクションログ出力
                Call asPutUserActionLog_Update_Check("締済みチェック","OK")
            End If
        

            '他ユーザ更新チェックを行う
            If xCheckOKFlag Then
                Select Case apObjVbs_Order.cfCheckUpdateAnotherUser(Request("strCreateDateTime") _
                                                                   ,Request("intTenpoCD") _
                                                                   ,Request("intBumonCD") _
                                                                   ,Request("intZenBumonFlag") _
                                                                   ,xUpdateTargetData(1,xIdx) _
                                                                   ,xUpdateTargetData(2,xIdx) _
                                                                   ,xUpdateTargetData(4,xIdx) _
                                                                   ,xUpdateTargetData(5,xIdx) _
                                                                   ,False)
                Case SQL_NG
                    apProcessingResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
                    Exit Function
                Case 1  '他ユーザ更新有り
                    'アクションログ出力
                    Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","NG")

                    'エラー配列に情報をセットし、次のループ処理へ
                        xCheckOKFlag = False
                        Call asSetErrorInformation(apCheckUpdateAnotherUser_Error _
                                                  ,xUpdateTargetData(6,xIdx) _
                                                  ,xUpdateTargetData(7,xIdx) _
                                                  ,xUpdateTargetData(5,xIdx) _
                                                  ,xShimeJikan _
                                                  ,xUpdateTargetData(0,xIdx))
                End Select
                'アクションログ出力
                Call asPutUserActionLog_Update_Check("他ユーザ更新チェック","OK")
            End If
        End If

        If xCheckOKFlag Then
            If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then
                '◆通常発注の場合◆
                'チェックOKの場合、H_発注Fへの登録更新処理を行う。 
                xTempUpdateCount = apObjVbs_Order.cfUpdateHacchuF(apShimeJikiKubun _
                                                                 ,Request("strCreateDateTime") _
                                                                 ,Request("intTenpoCD") _
                                                                 ,Request("intBumonCD") _
                                                                 ,Request("intZenBumonFlag") _
                                                                 ,xUpdateTargetData(1,xIdx) _
                                                                 ,xUpdateTargetData(2,xIdx) _
                                                                 ,xUpdateTargetData(4,xIdx) _
                                                                 ,xUpdateTargetData(5,xIdx) _
                                                                 ,xUpdateDateTime)
                Select Case xTempUpdateCount
                Case SQL_NG     '処理エラー
                    'エラー配列に情報をセットし、次のループ処理へ
                        xCheckOKFlag = False
                        Call asSetErrorInformation(apUpdateHacchuF_Error _
                                                  ,xUpdateTargetData(6,xIdx) _
                                                  ,xUpdateTargetData(7,xIdx) _
                                                  ,xUpdateTargetData(5,xIdx) _
                                                  ,xShimeJikan _
                                                  ,xUpdateTargetData(0,xIdx))
                Case 0      '更新対象無し
                Case Else   '更新件数
                    '更新結果件数を加算
                    apUpdateResultCount = apUpdateResultCount + xTempUpdateCount
                End Select
            Else
                '◆即受追加発注の場合◆
                'チェックOKの場合、各テーブルへの登録更新処理を行う。 
                xTempUpdateCount = afExecuteTuikaHatchu(Request("strCreateDateTime") _
                                                       ,Request("intTenpoCD") _
                                                       ,Request("intBumonCD") _
                                                       ,Request("intZenBumonFlag") _
                                                       ,xUpdateTargetData(1,xIdx) _
                                                       ,xUpdateTargetData(2,xIdx) _
                                                       ,xUpdateTargetData(3,xIdx) _
                                                       ,xUpdateTargetData(4,xIdx) _
                                                       ,xUpdateTargetData(5,xIdx) _
                                                       ,xUpdateDateTime)
                Select Case xTempUpdateCount
                Case SQL_NG     '処理エラー
                    'エラー配列に情報をセットし、次のループ処理へ
                        xCheckOKFlag = False
                        Call asSetErrorInformation(apUpdateHacchuF_Error _
                                                  ,xUpdateTargetData(6,xIdx) _
                                                  ,xUpdateTargetData(7,xIdx) _
                                                  ,xUpdateTargetData(5,xIdx) _
                                                  ,xShimeJikan _
                                                  ,xUpdateTargetData(0,xIdx))
                Case 0      '更新対象無し
                Case Else   '更新件数
                    '更新結果件数を加算
                    apUpdateResultCount = apUpdateResultCount + xTempUpdateCount
                End Select
            End If
        End If
    Next

    Call asCreateHtml_UpdateResult()

    'アクションログ出力(更新終了)
    Call asPutUserActionLog_Update_End(apUpdateResultCount)

    afUpdate = True
End Function

Function afGetUpdateTargetData(ByRef rReturnValue _
                              ,ByRef rUpdateTargetData() _
                              ,ByVal vCreateDateTime _
                              ,ByVal vTenpoCD _
                              ,ByVal vBumonCD)
'************************************************************************
'*  関数名      : afGetUpdateTargetData
'*  機能概要    : 更新対象データ取得
'*  引数        : rReturnValue      ：SQL実行結果戻り値
'*              : rUpdateTargetData ：更新対象データテーブル
'*              : vCreateDateTime   ：作成日時
'*              : vTenpoCD          ：店舗CD
'*              : vBumonCD          ：部門CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.6   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
        
    afGetUpdateTargetData = False

	Call csMonitorLog("meisai_ajax.asp", "afGetUpdateTargetData")


    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      COUNT(*)          AS 件数 "
    xSql = xSql & "    , W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.営業所CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.納品日  "
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "FROM WH_発注入力更新2014 AS W WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    W.作成日時 = ? "
    xSql = xSql & "    AND W.AspitID = ? "
    xSql = xSql & "    AND W.企業CD = ? "
    xSql = xSql & "    AND W.店舗CD = ? "
    If Request("intZenBumonFlag") = 0 Then
        xSql = xSql & "    AND W.部門CD = ? "
    End If
    xSql = xSql & "    AND ((W.更新ﾌﾗｸﾞ = 1) OR (W.摘要更新ﾌﾗｸﾞ = 1 AND W.発注量 > 0)) "
    xSql = xSql & "    AND ((W.ID = 'NEW' AND W.発注量 <> 0) OR (W.ID <> 'NEW'))"
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.営業所CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.納品日 "
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.納品日 "

    Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    If Request("intZenBumonFlag") = 0 Then
        Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
    End If

	Call csSQLMonitorLog("meisai_ajax.asp", "afGetUpdateTargetData", xSql, xParameterList)

    rReturnValue = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rUpdateTargetData, "afGetUpdateTargetData(meisai_ajax.asp)",apstrLogName,apblnConst_DebugMode)
    Select Case rReturnValue
    Case SQL_SUCCESS
        afGetUpdateTargetData = True
    Case SQL_DATA_NONE
        afGetUpdateTargetData = True
    Case Else
        'SQL_NG
		apProcessingResult = cfIIf(cfSystemRetryPossible(rReturnValue), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing
        
End Function

'************************************************************************
'*  関数名      : asSetErrorInformation
'*  機能概要    : エラー情報を配列にセットする
'*  引数        : rErrorInfomation：エラー情報格納用配列
'*              : vShiiresakiMei  ：仕入先(配送部門)名
'*              : vHaisoPattern   ：配送パターン
'*              : vNohimbi        ：納品日
'*              : vShimeJikan     ：締時間
'*              : vUpdateCont     ：対象件数
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Sub asSetErrorInformation(ByRef rErrorInfomation _
                         ,ByVal vShiiresakiMei _
                         ,ByVal vHaisoPattern _
                         ,ByVal vNohimbi _
                         ,ByVal vShimeJikan _
                         ,ByVal vUpdateCont)
    If IsArray(rErrorInfomation) Then
        Redim Preserve rErrorInfomation(4,Ubound(rErrorInfomation,2)+1)
    Else
        Redim rErrorInfomation(4,0)
    End If
    rErrorInfomation(0,Ubound(rErrorInfomation,2)) = vShiiresakiMei   '仕入先(配送部門)名
    rErrorInfomation(1,Ubound(rErrorInfomation,2)) = vHaisoPattern    '配送パターン
    rErrorInfomation(2,Ubound(rErrorInfomation,2)) = vNohimbi         '納品日
    rErrorInfomation(3,Ubound(rErrorInfomation,2)) = vShimeJikan      '締時間
    rErrorInfomation(4,Ubound(rErrorInfomation,2)) = vUpdateCont      '対象件数

End Sub

'************************************************************************
'*  関数名      : afUpdateWH_HatchuNyuryokuKoshin2014
'*  機能概要    : WH_発注入力更新2014を更新する
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : ページ遷移時、更新押下時に使用
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.4.13  発注量テキストにスペースが入るとページ遷移時にエラーとなる不具合に対応 by 土井
'*              : Rev 16.5.13  発注量に「+」,「3 1」等を入力してページ遷移時するとエラーとなる不具合を修正 by 田坂
'*              : Rev 21.8.6   No.253 SESSIONID削除 AspitID追加 by 横尾  
'************************************************************************
Function afUpdateWH_HatchuNyuryokuKoshin2014()
    Dim xSql
    Dim xTempCnt
    Dim xIdx
    Dim xHatchuryo
    Dim xResultCode

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList

    Dim xarrNohimbi           '納品日配列
    Dim xarrShokuzaiCD        '食材CD配列
    Dim xarrShiiresakiCD      '仕入先CD配列
    Dim xarrHaisoBumonCD      '配送部門CD配列
    Dim xarrHaisoPatternCD    '配送パターンCD配列
    Dim xarrHatchuryo         '発注量配列
    Dim xarrBumonCD           '部門CD配列

    On Error Resume Next    'No.15_050 エラー検知、操作ログ取得リリース時のエラー対応として暫定でこの行を残す。
                            'これが無いと発注量を削除して更新した場合に「If xarrHatchuryo(xIdx) = "" Then」の行で「インデックスが有効範囲にありません。」が発生する。
                            'On Error Resume Next時にはxHatchuryo = 0となり結果は正常に更新される。
                            '次回案件対応時に合わせて要修正。

	Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014")

    xarrNohimbi         = Split(Request("strNohimbiCsv"),",")
    xarrShokuzaiCD      = Split(Request("strShokuzaiCDCsv"),",")
    xarrShiiresakiCD    = Split(Request("lngShiiresakiCDCsv"),",")
    xarrHaisoBumonCD    = Split(Request("lngHaisoBumonCDCsv"),",")
    xarrHaisoPatternCD  = Split(Request("intHaisoPatternCDCsv"),",")
    xarrHatchuryo       = Split(Request("lngHatchuryoCsv"),",")
    xarrBumonCD         = Split(Request("intBumonCDCsv"),",")

    For xIdx = 0 To Ubound(xarrShokuzaiCD)
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE [WH_発注入力更新2014] SET  "
        xSql = xSql & "    [発注量] = ? "
        xSql = xSql & "    , [金額] = ROUND(? * 発注単価 + 0.49,0)"
        xSql = xSql & "    , [更新ﾌﾗｸﾞ] = CASE 検索時発注量 WHEN ? THEN 0 ELSE 1 END "
        xSql = xSql & "WHERE "
        xSql = xSql & "    [作成日時] = ? "
        xSql = xSql & "    AND [AspitID] = ? "
        xSql = xSql & "    AND [企業CD] = ? "
        xSql = xSql & "    AND [店舗CD] = ? "
        xSql = xSql & "    AND [部門CD] = ? "
        xSql = xSql & "    AND [納品日] = ? "
        xSql = xSql & "    AND [指定科目CD] = ? "
        xSql = xSql & "    AND [食材CD] = ? "
        xSql = xSql & "    AND [仕入先CD] = ? "
        xSql = xSql & "    AND [配送部門CD] = ? "
        xSql = xSql & "    AND [配送ﾊﾟﾀｰﾝCD] = ? "

        If xarrHatchuryo(xIdx) = "" Then
            xHatchuryo = 0
        Else
            xHatchuryo = xarrHatchuryo(xIdx)
        End If

        Call xParameterList.AddMoney(xHatchuryo)                            '発注量
        Call xParameterList.AddMoney(xHatchuryo)                            '発注量
        Call xParameterList.AddMoney(xHatchuryo)                            '発注量

        Call xParameterList.AddVarchar(Request("strCreateDateTime"), 19)    '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
'        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
        Call xParameterList.AddNumeric(xarrBumonCD(xIdx), 4, 0)             '部門CD
        Call xParameterList.AddVarchar(xarrNohimbi(xIdx), 10)               '納品日
        Call xParameterList.AddNumeric(Request("intShiteiKamokuCD"), 4, 0)  '指定科目CD
        Call xParameterList.AddVarchar(xarrShokuzaiCD(xIdx), 13)            '食材CD
        Call xParameterList.AddNumeric(xarrShiiresakiCD(xIdx), 8, 0)        '仕入先CD
        Call xParameterList.AddNumeric(xarrHaisoBumonCD(xIdx), 8, 0)        '配送部門CD
        Call xParameterList.AddNumeric(xarrHaisoPatternCD(xIdx), 4, 0)      '配送ﾊﾟﾀｰﾝCD

		Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014", xSql, xParameterList)

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
		    apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If

    Next

    apProcessingResult = P_CON_AJAX_RESULT_SUCCESS

    Set xParameterList = Nothing
    afUpdateWH_HatchuNyuryokuKoshin2014 = True

End Function

'************************************************************************
'*  関数名		: Function afCheckFurikaeFile()
'*  機能概要	: G_振替Fの存在チェック
'*  引数		: rExistFurikaeFlg : True:存在する False:存在しない
'*  戻り値		: True:正常終了 False:異常終了
'*  備考		: 
'*  更新履歴	: Rev 16.3.8   CPU負荷軽減のため、発注入力更新ワークSQL分割 by 末永
'************************************************************************
Function afCheckFurikaeFile(ByRef rExistFurikaeFlg)

    Dim xParameterList
    Dim xSql
    Dim xTempCnt
    Dim xTempTbl()
    Dim xResultCode
        
    afCheckFurikaeFile = False
    rExistFurikaeFlg = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1"
    xSql = xSql & "  [企業CD]"
    xSql = xSql & " FROM [G_振替F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ? "
    xSql = xSql & " AND [振替日] >= ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                                               '企業CD
    Call xParameterList.AddVarchar(Format(DateAdd("d",-7,Request("strHatchuSoteibi")),"yyyy/mm/dd"), 10)    '振替日

    'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afCheckFurikaeFile(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rExistFurikaeFlg = True
        afCheckFurikaeFile = True
    Case SQL_DATA_NONE
        afCheckFurikaeFile = True
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

'************************************************************************
'*  関数名      : asCreateHtml_UpdateResult()
'*  機能概要    : 更新結果HTMLを生成する
'*  引数        : 
'*              : 
'*  備考        : ページ遷移時、更新押下時に使用
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 19.10.29 No.19_035 更新後メッセージ調整 by 小川
'************************************************************************
Sub asCreateHtml_UpdateResult()
    Dim xIdx

	Call csMonitorLog("meisai_ajax.asp", "asCreateHtml_UpdateResult")

%>
    <br />
    <div class="BoldRed DispCenter">
        <%If apUpdateResultCount = 0 Then%>
            <%=MSG_INF023%>
        <%Else%>
            <%=apUpdateResultCount%> / <%=Request("intSearchResultCount")%> 件 の発注データを確かに更新しました。<br />
            <br />
            <br />
            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                引続き発注入力する場合、検索条件を指定して、検索実行ボタンを押してください。
                <%If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then  %>
                    <br />入力済みの食材を確認する場合、発注入力済検索実行ボタンを押してください。
                <%End If %>
            <%Else%>
                引続き発注入力する場合、<br />
                条件表示ボタン押下後、<br />
                検索条件を指定して検索実行ボタンを押してください。
                <%If apintTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then  %>
                    <br /><br />
                    入力済みの食材を確認する場合、<br />
                    条件表示ボタン押下後、<br />
                    発注入力済検索実行ボタンを押してください。
                <%End If %>
            <%End If%>
        <%End If%>
    </div>
<%

    '締時間跨ぎチェックエラー
    Call asCreateHtml_ErrorInformation(apCheckShimeTimeOver_Error,MSG_ERR050)

    '締済みチェックエラー
    Call asCreateHtml_ErrorInformation(apCheckShimeZumi_Error,MSG_ERR051)

    '他ユーザ更新チェックエラー
    Call asCreateHtml_ErrorInformation(apCheckUpdateAnotherUser_Error,MSG_ERR052)

    'H_発注Fへの登録更新処理エラー
    Call asCreateHtml_ErrorInformation(apUpdateHacchuF_Error,MSG_ERR053)

End Sub

'************************************************************************
'*  関数名      : asCreateHtml_ErrorInformation()
'*  機能概要    : エラー情報HTMLを生成する
'*  引数        : vErrorInfomation：エラー情報配列
'*              : vErrorMessage   ：エラーメッセージ
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_ErrorInformation(ByVal vErrorInfomation(),ByVal vErrorMessage)
    Dim xIdx

	Call csMonitorLog("meisai_ajax.asp", "asCreateHtml_ErrorInformation")

    If IsArray(vErrorInfomation) Then%>
        <br />
        <div class="DispCenter">
            <span class="BoldRed"><%=vErrorMessage%></span>
            <table class="tbl_radius tbl_shadow tbl_border" align="center">
                <thead>
                    <tr>
                        <th class="sub_cell_header">仕入先(配送部門)名</th>
                        <th class="sub_cell_header">配送パターン</th>
                        <th class="sub_cell_header">納品日</th>
                        <th class="sub_cell_header">締時間</th>
                        <th class="sub_cell_header">対象件数</th>
                    </tr>
                </thead>
                <tbody>
                  <%For xIdx = 0 To Ubound(vErrorInfomation,2)%>
                        <tr>
                            <td class='cell_field'><%=vErrorInfomation(0,xIdx)%></td>             <!--仕入先(配送部門)名-->
                            <td class='cell_field'><%=vErrorInfomation(1,xIdx)%></td>             <!--配送パターン-->
                            <td class='cell_field cell_center'><%=vErrorInfomation(2,xIdx)%></td> <!--納品日-->
                            <td class='cell_field cell_center'><%=vErrorInfomation(3,xIdx)%></td> <!--締時間-->
                            <td class='cell_field cell_right'><%=vErrorInfomation(4,xIdx)%></td>  <!--対象件数-->
                        </tr>
                  <%Next%>
                </tbody>
            </table>
        </div>
<%
    End If
End Sub

'************************************************************************
'*  関数名      : afDeleteFromOrderBook
'*  機能概要    : 店舗オーダーブックから削除
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : OB設定の削除ボタン押下時の処理
'*              : 業態オーダーブックは当画面では削除不可
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afDeleteFromOrderBook()
    Dim xSql
    Dim xTempCnt
    Dim xResultCode

	Call csMonitorLog("meisai_ajax.asp", "afDeleteFromOrderBook")

    'アクションログ出力
    Call asPutUserActionLog_Delete_OrderBook_Start(Request("strShokuzaiCD"),Request("intHatchuBunruiCD"))

    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList


    xSql = ""
    xSql = xSql & "DELETE FROM M_ｵｰﾀﾞﾌﾞｯｸ  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業CD = ? "
    xSql = xSql & "    AND 店舗CD = ? "
    xSql = xSql & "    AND 発注分類CD = ? "
    xSql = xSql & "    AND 食材CD = ? "

    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)          '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)        '店舗CD
    Call xParameterList.AddNumeric(Request("intHatchuBunruiCD"), 4, 0) '発注分類CD
    Call xParameterList.AddVarchar(Request("strShokuzaiCD"), 13)       '食材CD

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDeleteFromOrderBook(meisai_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        'アクションログ出力
        asPutUserActionLog_Delete_OrderBook_End("NG")
        apProcessingResult = P_CON_AJAX_RESULT_ORDERBOOK_DELETE_FAILED
        Set xParameterList = Nothing
        Exit Function
    End If    

    'アクションログ出力
    asPutUserActionLog_Delete_OrderBook_End("OK")

    Set xParameterList = Nothing
    afDeleteFromOrderBook = True

End Function

'************************************************************************
'*  関数名      : afDispHatchuryo
'*  機能概要    : 表示用発注量を生成
'*  引数        : vMark：""：更新されていない、"*"：更新されている
'*              : vHatchuryo：発注量
'*  戻り値      : 表示用発注量
'*  備考        : 
'*  更新履歴    : Rev 14. 2. 6 新規作成 by 田坂
'************************************************************************
Function afDispHatchuryo(ByVal vMark,ByVal vHatchuryo)
    Dim xTempHatchuryo

    If vMark = "" And vHatchuryo = 0 Then
        xTempHatchuryo = ""
    Else
        xTempHatchuryo = vHatchuryo
    End If
    afDispHatchuryo = xTempHatchuryo
End Function

'************************************************************************
'*  関数名      : afDispKensakujiHatchuryo
'*  機能概要    : 検索時発注量を生成
'*  引数        : vKensakujiHatchuryo   ：検索時発注量
'*  戻り値      : 検索時発注量
'*  備考        : 
'*  更新履歴    : Rev 14. 2.19 新規作成 by 田坂
'************************************************************************
Function afDispKensakujiHatchuryo(ByVal vKensakujiHatchuryo)
    Dim xTempHatchuryo

    xTempHatchuryo = vKensakujiHatchuryo

    If CLng(vKensakujiHatchuryo) = 0 Then
        xTempHatchuryo = ""
    End If

    afDispKensakujiHatchuryo = xTempHatchuryo
End Function

'************************************************************************
'*  関数名      : asCreateHtml_IdxData
'*  機能概要    : オーダブック削除時のHIDDENを作成
'*  引数        : なし
'*  戻り値      : なし
'*  備考        : 
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Sub asCreateHtml_IdxData()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
    <input type="hidden" id="hidShokuzaiIdx" value="<% = Request("intShokuzaiIdx") %>"/>
    <input type="hidden" id="hidResult" value="<% = apProcessingResult %>"/>

<%
End Sub
%>

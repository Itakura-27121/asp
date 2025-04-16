<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->
<!--#INCLUDE FILE="../thf110/const.asp"-->
<!--#INCLUDE FILE="../thf110/common.asp"-->
<!--#INCLUDE FILE="../thf110/UserActionLog.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_order_cpt.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax.asp
'*  機能概要    : 明細部のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 14.12.24 IE8で100件表示後のページ遷移がエラーとなる現象を回避 by 森川
'*              : Rev 15.2.24  締時間設定無しチェックを廃止 by 鈴木
'*              : Rev 15.9.25  発注データが無いと摘要リンクが表示されない不具合に対応 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.1.28  検索処理時のレスポンス対応 by 森川
'*              : Rev 16.2.2   検索処理時のレスポンス対応_2 by 森川
'*              : Rev 16.2.8   検索処理時のレスポンス対応_3、前週累計発注量が計算されない不具合等対応 by 森川
'*              : Rev 16.3.14  ウインドウサイズが小さい時に明細の先頭のテキストボックスの上部が隠れる不具合対応 by 森川
'*              : Rev 16.6.7   PC以外の場合、入力チェックエラー時に、前の値に戻すように修正 by 吉村
'*              : Rev 16.9.1   発注想定日が配送不可の場合に、他の週の同曜日が確定入力納品日となってしまう不具合対応 by 森川
'*              : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.25 数値入力用InputNumber導入（タブレット・スマートフォン） by 吉村
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              :             【保守対応】タイムアウト対応(afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork インデックス指定) by tamura
'*              : Rev 18.9.19 【保守対応】部門DB側チェック追加(help-2478) by tamura
'*              :              追加したafCheckExistsBumonは、PHP版では不要。(詳細は関数備考に記載)
'*              : Rev 18.11.26 No.18_049 タイムアウト・内部エラー改善(s-894) by 鈴木
'*              : Rev 19.8.28  【保守対応】 明細部のレイアウト不具合対応(help-4258) by 末永
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 小川・川浪
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.8.12  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'*              : Rev 24.5.9   V2A9-1060 【週間発注入力】入力ができない日がある(help-11487) by 森口
'*              : Rev 25.01.29 V2A9-1185 help-13204 発注実績の詳細を確認したい by 廣瀬
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
    '■変数宣言
    Dim apProcessingResult                                      '処理結果(P_CON_AJAX_RESULT_～～が格納される)
    Dim objBASP
    Set objBASP = Server.CreateObject("BASP21")
    
    '【当ファイル内で格納するデータ用変数】
    Dim apstrCreateDateTime                                     'ワーク作成日時
    Dim aparrHatchuHyojiKomoku()                                '明細表示項目
    Dim aparrMeisaiData()                                       '明細データ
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
    Dim apIsExistInputData                                      '入力中データ有無フラグ(True：入力中データ有り、False：入力中データ無し)
    Dim apUpdateResultCount                                     '更新結果件数
    Dim apWeekDayColorDivisionTable()                           '曜日色区分
    Dim apNohimbiTokubetsuLabelChikan                           '特別ラベル置換納品日(スマホ)
    Dim apBumonCD                                               '部門CD
    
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
    
    Call csMonitorLog("meisai_ajax.asp", "START")
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    apBumonCD = Request("intBumonCD")
    
    Set apObjVbs_Order = New vbs_order_cpt
    
    '入力済み検索か否かをセット
    apObjVbs_Order.IsEnteredSearch = (cfTryCLng(Request("intShoriMode"),0)=P_CON_SHORI_MODE_SEARCH_ENTERD)
    Call apObjVbs_Order.SetRequiredItem(Request("strLogName"),apblnConst_DebugMode)
    
    
    'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
    If Request("strShokuzaiMeisho") <> "" Then
        '食材名称をデコード
        Dim apTempShokuzaiMeisho
        apTempShokuzaiMeisho = cfRequestToCStrWithBASP("strShokuzaiMeisho", objBASP)
    End If
    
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
        Case P_CON_AJAX_RESULT_SUCCESS                      '処理成功
        Case Else   '各種エラー(javascript側でメッセージを表示)
            Response.Clear()    'エラー時は定数のみを返す
            Response.Write(apProcessingResult)
        End Select
    End If
    
    Set apObjVbs_Order = Nothing
    Set objBASP = Nothing
    
    Call csMonitorLog("meisai_ajax.asp", "END" & vbCrLf)
    
'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェックを追加 by 吉村
'*              : Rev 18.9.19 【保守対応】部門DB側チェック追加(help-2478) by tamura
'*              : Rev 25.01.29 V2A9-1185 help-13204 発注実績の詳細を確認したい by 廣瀬
'************************************************************************
Sub asMain()
    Dim xintShoriMode
    
    Call csMonitorLog("meisai_ajax.asp", "asMain")
    
    '--------------------------------------------------
    ' パラメータチェック
    '--------------------------------------------------
    xintShoriMode = CLng(Request("intShoriMode"))
    If xintShoriMode = P_CON_SHORI_MODE_SEARCH Or _
       xintShoriMode = P_CON_SHORI_MODE_SEARCH_ENTERD Then
        '・検索or発注入力済に配送パターンCDの指定値が存在しない』場合はＮＧ
        If Request("intHaisoPatternCD") <> "" And Not IsNumeric(Request("intHaisoPatternCD")) Then
            Call asErrorLogForParameterShortness("asMain(meisai_ajax.asp)", "intHaisoPatternCD is wrong :" & Request("intHaisoPatternCD"), Request("strLogName"))
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_PARAMETER_SHORTNESS
            Exit Sub
        End If
    End If
    If xintShoriMode = P_CON_SHORI_MODE_UPDATE Then
        '・更新時に『作成日時が妥当な日時でない』場合はＮＧ
        If Not IsDate(Request("strCreateDateTime")) Then
            Call asErrorLogForParameterShortness("asMain(meisai_ajax.asp)", "strCreateDateTime wrong :" & Request("strCreateDateTime"), Request("strLogName"))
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
                                            ,Request("intHyojiJoken") _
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
                                            ,Request("strKitembi") _
                                            )
        
        '部門CD = 0 or 数値以外(空) の場合部門チェック追加 ●PHP移植の際は、この関数は不要。
        If cfTryCLng(Request("intBumonCD"), 0) = 0 then
            If Not afCheckExistsBumon() then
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
        
        '発注想定日チェック
        If Request("strHatchuSoteibi") < apObjVbs_Order.cfGetHatchuSoteibi() Then
            apProcessingResult = P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST
            Exit Sub
        End If
        
        '作成日時をセット
        apstrCreateDateTime = cfSetDatetime()
        
        '操作監視履歴(検索開始)
        If Not cfSrchWriteLog(False,apstrCreateDateTime) Then
            Exit Sub
        End If
        
        '明細部の表示前処理
        If Not afPrepareDisplayMeisai() Then
            Exit Sub
        End If
        
        '明細表示項目取得
        If Not afGetMeisaiHyojiKomoku() Then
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
        'HIDDEN生成
        Call asCreateHtml_IdxData()
    Case P_CON_SHORI_MODE_TRANSITION_THF010 '発注条件設定へ遷移
        'アクションログ出力
        Call asPutUserActionLog_Transition("THF010",CBool(Request("blnUnUpdateDataExistsFlag")))
    Case P_CON_SHORI_MODE_ORDERBOOK_SETTING 'オーダーブック設定
        'アクションログ出力
        Call asPutUserActionLog_Setting_OrderBook(Request("strShokuzaiCD"))
    Case P_CON_SHORI_MODE_GET_HEADER_DATE_PART  'ヘッダ部日付取得(タブレット・スマホ)
        '曜日色区分取得
        If Not afGetWeekDayColorDivision() Then
            Exit Sub
        End If
        
        'MNT特別ラベル置換取得
        If Not afGetMNT_TokubetsuLabelChikan() Then
            Exit Sub
        End If
        
        'HTML生成
        Call asCreateHtml_HeaderDatePart()
    Case P_CON_SHORI_MODE_UPDATE_WORK_HATCHURYO 'ワーク更新(発注量)
        If Not afUpdateWH_HatchuNyuryokuKoshin2014() Then
            Exit Sub
        End If
    End Select
    
    apProcessingResult = P_CON_AJAX_RESULT_SUCCESS
End Sub

'************************************************************************
'*  関数名      : afGetMeisaiHyojiKomoku
'*  機能概要    : 明細表示項目取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetMeisaiHyojiKomoku()
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    Call csMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku")
    Set xParameterList = New ParameterList
    
    '発注基本マスタで設定された発注入力用の表示項目データを取得
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      MNT_発注表示項目.項目ID "
    xSql = xSql & "    , ISNULL(MNT_特別ﾗﾍﾞﾙ置換.置換ﾗﾍﾞﾙ, MNT_発注表示項目.表示項目名) AS 表示項目名 "
    xSql = xSql & "    , MNT_発注表示項目.項目説明DIVID "
    xSql = xSql & "    , MNT_発注表示項目.TBL項目名  "
    xSql = xSql & "FROM MNT_発注表示項目 WITH (NOLOCK)  "
    xSql = xSql & "    INNER JOIN M_企業別週間発注表示項目設定 WITH (NOLOCK)  "
    xSql = xSql & "        ON M_企業別週間発注表示項目設定.項目ID = MNT_発注表示項目.項目ID  "
    xSql = xSql & "        AND M_企業別週間発注表示項目設定.企業CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    xSql = xSql & "    LEFT JOIN MNT_特別ﾗﾍﾞﾙ置換 WITH (NOLOCK) "
    xSql = xSql & "        ON MNT_特別ﾗﾍﾞﾙ置換.元ﾗﾍﾞﾙ = MNT_発注表示項目.表示項目名  "
    xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業CD = M_企業別週間発注表示項目設定.企業CD  "
    xSql = xSql & "        AND MNT_特別ﾗﾍﾞﾙ置換.企業区分 = 3  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    MNT_発注表示項目.表示区分 = 1  "
    xSql = xSql & "    AND MNT_発注表示項目.発注週間入力区分 = 1 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    M_企業別週間発注表示項目設定.表示順 "
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku1", xSql, xParameterList)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, aparrHatchuHyojiKomoku, "afGetMeisaiHyojiKomoku(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
        xSql = xSql & "    AND MNT_発注表示項目.発注週間入力区分 = 1 "
        xSql = xSql & "    AND MNT_発注表示項目.標準表示項目区分 <> 0 "
        xSql = xSql & "ORDER BY "
        xSql = xSql & "    MNT_発注表示項目.表示順 "
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afGetMeisaiHyojiKomoku2", xSql, xParameterList)
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, aparrHatchuHyojiKomoku, "afGetMeisaiHyojiKomoku(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー時処理を修正・配送可能な配送パターンが無い場合は検索データ無し by 吉村
'************************************************************************
Function afCreateWorkData()
    '【食材データ取得用】
    Dim xArrShokuzaiData()  '食材データ配列
    Dim xResultValue        '戻り値
    Dim xResultCode
    
    '【配送可能な配送パターン取得用】
    Dim xargShiiresakiCD                '引数用仕入先CD(引継ぎ仕入先CD=0の場合、"")
    Dim xargHaisoBumonCD                '引数用配送部門CD(引継ぎ配送部門CD=0の場合、"")
    Dim xHaisoPatternList_Shiiresaki()  '仕入先の配送パターン配列
    Dim xHaisoPatternCount_Shiiresaki   '仕入先の配送パターン件数
    Dim xHaisoPatternList_HaisoBumon()  '配送部門の配送パターン配列
    Dim xHaisoPatternCount_HaisoBumon   '配送部門の配送パターン件数
    Dim xHaisoPatternList               '配送パターン情報配列
    Dim xEffectiveHaisoPatternExistsFlag'有効配送パターン存在フラグ
    xEffectiveHaisoPatternExistsFlag = False
    Call csMonitorLog("meisai_ajax.asp", "afCreateWorkData")
    
    '-----------------------------
    ' 食材データを取得
    '-----------------------------
    xResultValue = apObjVbs_Order.cfGetShokuzaiData(Request("intTenpoCD") _
                                                   ,Request("intBumonCD") _
                                                   ,0 _
                                                   ,Request("strKitembi") _
                                                   ,"" _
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
        If apObjVbs_Order.IsSystemRetryPossible Then
            apProcessingResult = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apProcessingResult = G_CON_RESULT_CODE_NG
            '調査のため、パラメータ不足時用のエラーログを出力しておく
            Call asErrorLogForParameterShortness("afCreateWorkData(meisai_ajax.asp)", "apObjVbs_Order.cfGetShokuzaiData is failed.", Request("strLogName"))
        End If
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
        xHaisoPatternCount_Shiiresaki = apObjVbs_Order.cfGetShiiresakiHaisoPattern("" _
                                                                                  ,Session("Wk_ComCd") _
                                                                                  ,Request("intTenpoCD") _
                                                                                  ,Request("intBumonCD") _
                                                                                  ,Request("strHatchuSoteibi") _
                                                                                  ,xargShiiresakiCD _
                                                                                  ,Request("intHaisoPatternCD") _
                                                                                  ,"" _
                                                                                  ,Request("strSenimoto") _
                                                                                  ,xHaisoPatternList_Shiiresaki)
        Select Case xHaisoPatternCount_Shiiresaki
        Case -99    '処理エラー
            apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        Case 0      'データ無し
        Case Else   'データ有り
            '配送可能な配送パターン配列にセット
            If Not afSetHaisoPatternList_HaisoOK(True,xHaisoPatternList_Shiiresaki,xHaisoPatternList,xEffectiveHaisoPatternExistsFlag) Then
                Exit Function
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
        xHaisoPatternCount_HaisoBumon = apObjVbs_Order.cfGetHaisobumonHaisoPattern("" _
                                                                                  ,Session("Wk_ComCd") _
                                                                                  ,Request("intTenpoCD") _
                                                                                  ,Request("intBumonCD") _
                                                                                  ,Request("strHatchuSoteibi") _
                                                                                  ,xargHaisoBumonCD _
                                                                                  ,Request("intHaisoPatternCD") _
                                                                                  ,"" _
                                                                                  ,Request("strSenimoto") _
                                                                                  ,xHaisoPatternList_HaisoBumon)
        Select Case xHaisoPatternCount_HaisoBumon
        Case -99    '処理エラー
            apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Exit Function
        Case 0      'データ無し
        Case Else   'データ有り
            '配送可能な配送パターン配列にセット
            If Not afSetHaisoPatternList_HaisoOK(False,xHaisoPatternList_HaisoBumon,xHaisoPatternList,xEffectiveHaisoPatternExistsFlag) Then
                Exit Function
            End If
        End Select
    End If

    '配送可能な配送パターンが無い場合は検索データ無し（thf020を踏襲）
    If Not IsArray(xHaisoPatternList) Then
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
        Exit Function
    End If

    '-----------------------------------------------
    ' 発注入力用ワークテーブルに登録
    '-----------------------------------------------
    If Not afInsertWH_HatchuNyuryokuKoshin2014(xArrShokuzaiData,xHaisoPatternList) Then
        Exit Function
    End If
    
    '-----------------------------------------------
    ' 発注実績データを取得し、ワークテーブルを更新する
    '-----------------------------------------------
    If Not afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork() Then
        Exit Function
    End If
    
    afCreateWorkData = True
    
End Function

'************************************************************************
'*  関数名      : afSetHaisoPatternList_HaisoOK
'*  機能概要    : 配送パターンをチェックし配送可能な配送パターン配列を生成する
'*  引数        : vShiiresakiFlag                 ：仕入先フラグ(True:仕入先、False:配送部門)
'*              : vHaisoPatternList()             ：配送パターンリスト
'*              : rHaisoPatternList_Week()        ：配送可能な配送パターンリスト
'*              : rEffectiveHaisoPatternExistsFlag：配送可能な配送パターン存在フラグ(True:配送可能な配送パターンが存在する、False:配送可能な配送パターンが存在しない)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 16.9.1   発注想定日が配送不可の場合に、他の週の同曜日が確定入力納品日となってしまう不具合対応 by 森川
'************************************************************************
Function afSetHaisoPatternList_HaisoOK(ByVal vShiiresakiFlag,ByVal vHaisoPatternList(),ByRef rHaisoPatternList_Week,ByRef rEffectiveHaisoPatternExistsFlag)
    Dim xIdx
    Dim xDayLoop
    Dim xDayLoopStart
    Dim xDayLoopMax
    Dim xNohinbiForCheck_Start      'チェック用納品日(開始日)
    Dim xNohinbiForCheck            'チェック用納品日
    Dim xResult
    Dim xHaisoPatternList_HaisoOK   '配送可能な配送パターン配列
    Dim xKakuteiZumiHattyuYobi     '発注想定日～基点日の間で確定入力納品日がある場合の発注曜日
    Dim xHatchuDateTime             '納品日に対する最終発注締時間（確定入力納品日判断用）
    
    Call csMonitorLog("meisai_ajax.asp", "afSetHaisoPatternList_HaisoOK")
    
    '発注想定日が起点日より小さい場合は、発注想定日からチェック開始
    '→Rev16.9.1 発注曜日の比較から発注想定日と最終発注日の比較に変更したため、常に基点日からチェックするよう変更
'    If Request("strHatchuSoteibi") < Format(DateAdd("d",-1,Request("strKitembi")),"yyyy/mm/dd") Then
'        xDayLoopStart = - DateDiff("d", Request("strHatchuSoteibi"), Format(DateAdd("d",-1,Request("strKitembi")),"yyyy/mm/dd"))
'        '基点日 - 発注想定日 + 6 (基点日と発注想定日の差 + 6日分) (チェックの最終日は変わらない)
'        xDayLoopMax = 7 '基点日前日 + 納品日0～6
'        xNohinbiForCheck_Start = Format(DateAdd("d",-xDayLoopStart,Request("strHatchuSoteibi")),"yyyy/mm/dd") '発注想定日からスタート
'    Else
        xDayLoopStart = 0
        xDayLoopMax = 7 '基点日前日 + 納品日0～6
        xNohinbiForCheck_Start = Format(DateAdd("d",-1,Request("strKitembi")),"yyyy/mm/dd") '基点日前日からスタート
'    End If
    
    '配送パターン単位でループ
    For xIdx = 0 To Ubound(vHaisoPatternList,2)
        xKakuteiZumiHattyuYobi = -1 '初期化
        If IsArray(rHaisoPatternList_Week) Then
            Redim Preserve rHaisoPatternList_Week(12,Ubound(rHaisoPatternList_Week,2)+1)
        Else
            Redim rHaisoPatternList_Week(12,0)
        End If
        If vShiiresakiFlag Then
            rHaisoPatternList_Week( 0,Ubound(rHaisoPatternList_Week,2)) = 0                         '配送区分(0:仕入先、1:配送部門)
            rHaisoPatternList_Week( 1,Ubound(rHaisoPatternList_Week,2)) = vHaisoPatternList(0,xIdx) '仕入先CD
            rHaisoPatternList_Week( 2,Ubound(rHaisoPatternList_Week,2)) = 0                         '配送部門CD
            rHaisoPatternList_Week( 3,Ubound(rHaisoPatternList_Week,2)) = vHaisoPatternList(1,xIdx) '配送ﾊﾟﾀｰﾝCD
            rHaisoPatternList_Week( 4,Ubound(rHaisoPatternList_Week,2)) = vHaisoPatternList(6,xIdx) '営業所CD
        Else
            rHaisoPatternList_Week( 0,Ubound(rHaisoPatternList_Week,2)) = 1                         '配送区分(0:仕入先、1:配送部門)
            rHaisoPatternList_Week( 1,Ubound(rHaisoPatternList_Week,2)) = 0                         '仕入先CD
            rHaisoPatternList_Week( 2,Ubound(rHaisoPatternList_Week,2)) = vHaisoPatternList(0,xIdx) '配送部門CD
            rHaisoPatternList_Week( 3,Ubound(rHaisoPatternList_Week,2)) = vHaisoPatternList(1,xIdx) '配送ﾊﾟﾀｰﾝCD
            rHaisoPatternList_Week( 4,Ubound(rHaisoPatternList_Week,2)) = 0                         '営業所CD
        End If
        rHaisoPatternList_Week( 5,Ubound(rHaisoPatternList_Week,2)) = 0                             '基点日前日納品日(0:納品不可, 1～7:発注曜日)
        rHaisoPatternList_Week( 6,Ubound(rHaisoPatternList_Week,2)) = 0                             '納品日0         (0:納品不可, 1～7:発注曜日)
        rHaisoPatternList_Week( 7,Ubound(rHaisoPatternList_Week,2)) = 0                             '納品日1         (0:納品不可, 1～7:発注曜日)
        rHaisoPatternList_Week( 8,Ubound(rHaisoPatternList_Week,2)) = 0                             '納品日2         (0:納品不可, 1～7:発注曜日)
        rHaisoPatternList_Week( 9,Ubound(rHaisoPatternList_Week,2)) = 0                             '納品日3         (0:納品不可, 1～7:発注曜日)
        rHaisoPatternList_Week(10,Ubound(rHaisoPatternList_Week,2)) = 0                             '納品日4         (0:納品不可, 1～7:発注曜日)
        rHaisoPatternList_Week(11,Ubound(rHaisoPatternList_Week,2)) = 0                             '納品日5         (0:納品不可, 1～7:発注曜日)
        rHaisoPatternList_Week(12,Ubound(rHaisoPatternList_Week,2)) = 0                             '納品日6         (0:納品不可, 1～7:発注曜日)
        
        'チェック用納品日を1日ずつ加算しながらループ
        For xDayLoop = xDayLoopStart To xDayLoopMax
            xNohinbiForCheck = Format(DateAdd("d",xDayLoop,xNohinbiForCheck_Start),"yyyy/mm/dd")
            xHatchuDateTime = ""
            If vShiiresakiFlag Then
                '仕入先の場合
                '指定の仕入先配送パターンが指定納品日で配送可能かチェックする
                xResult = apObjVbs_Order.cfCheckShiiresakiHaisoPossible_HacchuDateTime(apstrCreateDateTime _
                                                                                      ,"" _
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
                                                                                      ,xHaisoPatternList_HaisoOK _
                                                                                      ,xHatchuDateTime)
                Select Case xResult
                Case -99    '処理エラー
                    apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                    Exit Function
                Case 0      '配送不可
                Case 1      '配送可能
                    xHatchuDateTime = cfFormatDateYMD(xHatchuDateTime)
                    Call asHaisoPossibleProcess(xHaisoPatternList_HaisoOK,xHatchuDateTime,rHaisoPatternList_Week,rEffectiveHaisoPatternExistsFlag,xDayLoop,xDayLoopMax)
                End Select
            Else
                '配送部門の場合
                '指定の配送部門配送パターンが指定納品日で配送可能かチェックする
                xResult = apObjVbs_Order.cfCheckHaisobumonHaisoPossible_HacchuDateTime(apstrCreateDateTime _
                                                                                      ,"" _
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
                                                                                      ,xHaisoPatternList_HaisoOK _
                                                                                      ,xHatchuDateTime)
                Select Case xResult
                Case -99    '処理エラー
                    apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                    Exit Function
                Case 0      '配送不可
                Case 1      '配送可能
                    xHatchuDateTime = cfFormatDateYMD(xHatchuDateTime)
                    Call asHaisoPossibleProcess(xHaisoPatternList_HaisoOK,xHatchuDateTime,rHaisoPatternList_Week,rEffectiveHaisoPatternExistsFlag,xDayLoop,xDayLoopMax)
                End Select
            End If
        Next
    Next
    
    afSetHaisoPatternList_HaisoOK = True
End Function

'************************************************************************
'*  関数名      : asHaisoPossibleProcess
'*  機能概要    : 配送可の場合の処理
'*  引数        : vHaisoPatternList_HaisoOK：配送可能な配送パターン配列
'*              : vHatchuDateTime ：納品日に対する最終発注日
'*              : rHaisoPatternList_Week() ：配送可能な配送パターンリスト
'*              : rEffectiveHaisoPatternExistsFlag：配送可能な配送パターン存在フラグ(True:配送可能な配送パターンが存在する、False:配送可能な配送パターンが存在しない)
'*  備考        :
'*  更新履歴    : Rev 14.5.29  新規作成 by 田坂
'*              : Rev 16.9.1   発注想定日が配送不可の場合に、他の週の同曜日が確定入力納品日となってしまう不具合対応（発注想定日と最終発注日の比較で判断する） by 森川
'************************************************************************
Sub asHaisoPossibleProcess(ByVal vHaisoPatternList_HaisoOK(),ByVal vHatchuDateTime,ByRef rHaisoPatternList_Week(),ByRef rEffectiveHaisoPatternExistsFlag,ByRef rDayLoop,ByVal rDayLoopMax)
    
    Call csMonitorLog("meisai_ajax.asp", "asHaisoPossibleProcess")
    
'Rev16.9.1 常に基点日からチェックするよう変更
'    If rDayLoop <= 0 Then
'        If CLng(Request("intHyojiJoken")) = P_CON_HYOJIJOKEN_KAKUTEI Then
'            '最終日に移動
'            rDayLoop = rDayLoopMax
'        Else
'            '基点日-1に移動
'            rDayLoop = 0
'        End If
'        Exit Sub
'    End If
    
    If CLng(Request("intHyojiJoken")) = P_CON_HYOJIJOKEN_KAKUTEI And vHatchuDateTime <> Request("strHatchuSoteibi") Then
        rHaisoPatternList_Week(5 + rDayLoop,Ubound(rHaisoPatternList_Week,2)) = 0 '納品日0~6
    Else
        If vHatchuDateTime <> Request("strHatchuSoteibi") Then
            rHaisoPatternList_Week(5 + rDayLoop,Ubound(rHaisoPatternList_Week,2)) = vHaisoPatternList_HaisoOK(10,Ubound(vHaisoPatternList_HaisoOK,2)) +10 '納品日0~6
        Else
            rHaisoPatternList_Week(5 + rDayLoop,Ubound(rHaisoPatternList_Week,2)) = vHaisoPatternList_HaisoOK(10,Ubound(vHaisoPatternList_HaisoOK,2)) '納品日0~6
        End If
        rEffectiveHaisoPatternExistsFlag = True
    End If
End Sub

'************************************************************************
'*  関数名      : afInsertWH_HatchuNyuryokuKoshin2014
'*  機能概要    : ワークテーブル登録
'*  引数        : vArrShokuzaiData         ：食材データ配列
'*              : vHaisoPatternList_HaisoOK：配送可能な配送パターン配列
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.2.2   検索処理時のレスポンス対応_2 by 森川
'*              : Rev 16.2.8   検索処理時のレスポンス対応_3 by 森川
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.8.12  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
Function afInsertWH_HatchuNyuryokuKoshin2014(ByVal vArrShokuzaiData,ByVal vHaisoPatternList_HaisoOK)
    Dim xIdx_Shokuzai
    Dim xIdx_HaisoPattern
    Dim xIdx_Bumon
    Dim xIdx_Nohimbi
    Dim xSql
    Dim xTempCnt
    Dim xParameterList
    Dim xNohinYobi(6)
    Dim xResultCode
    Dim xSqlCount
    
    Call csMonitorLog("meisai_ajax.asp", "afInsertWH_HatchuNyuryokuKoshin2014-1")
    Set xParameterList = New ParameterList
    
    'ワーク削除
    xSql = ""
    xSql = xSql & " DELETE FROM WH_週間発注入力2014"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND AspitID = ?"
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)                              '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                               'AspitID
    Call csSQLMonitorLog("meisai_ajax.asp", "afInsertWH_HatchuNyuryokuKoshin2014", xSql, xParameterList)
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"),apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    xSql = ""
    xParameterList.Clear
    xSqlCount = 0
    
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
            
            If    (vHaisoPatternList_HaisoOK(0,xIdx_HaisoPattern) = 0 _
                   And CLng(vHaisoPatternList_HaisoOK(1,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(11,xIdx_Shokuzai)) _
                   And CLng(vHaisoPatternList_HaisoOK(3,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(22,xIdx_Shokuzai))) _
                   And CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) = 0 _
               Or (vHaisoPatternList_HaisoOK(0,xIdx_HaisoPattern) = 1 _
                   And CLng(vHaisoPatternList_HaisoOK(2,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) _
                   And CLng(vHaisoPatternList_HaisoOK(3,xIdx_HaisoPattern)) = CLng(vArrShokuzaiData(22,xIdx_Shokuzai))) Then
                
                '一致するものがあった場合、納品可否フラグをセット （納品日0～6）
                '‐納品日が開始日に満たない場合、「-1」 をセット
                '‐納品日が終了日を過ぎた場合、「-1」 をセット
                '※上記以外は、そのままの値を使用
                For xIdx_Nohimbi = 0 To 6
                    If Not (vArrShokuzaiData(24,xIdx_Shokuzai) <= Format(DateAdd("d",xIdx_Nohimbi,Request("strKitembi")),"yyyy/mm/dd") And _
                            Format(DateAdd("d",xIdx_Nohimbi,Request("strKitembi")),"yyyy/mm/dd") < vArrShokuzaiData(25,xIdx_Shokuzai)) Then
                        xNohinYobi(xIdx_Nohimbi) = -1
                    Else
                        xNohinYobi(xIdx_Nohimbi) = vHaisoPatternList_HaisoOK(6+xIdx_Nohimbi,xIdx_HaisoPattern)
                    End If
                Next
                
                '基点日～基点日+6 が ＠食材データ配列の開始日、終了日範囲内にあるかチェック
                If vArrShokuzaiData(24,xIdx_Shokuzai) <= Format(DateAdd("d",6,Request("strKitembi")),"yyyy/mm/dd") _
                   And Request("strKitembi") < vArrShokuzaiData(25,xIdx_Shokuzai) Then
                    'ワークテーブルに登録
                    
                    If xSqlCount = 0 Then
                        
                        xSql = "INSERT INTO WH_週間発注入力2014 (  "
                        xSql = xSql & "    WH_週間発注入力2014.作成日時 "
                        xSql = xSql & "    , WH_週間発注入力2014.AspitID "
                        xSql = xSql & "    , WH_週間発注入力2014.企業CD "
                        xSql = xSql & "    , WH_週間発注入力2014.店舗CD "
                        xSql = xSql & "    , WH_週間発注入力2014.部門CD "
                        xSql = xSql & "    , WH_週間発注入力2014.基点日 "
                        xSql = xSql & "    , WH_週間発注入力2014.指定科目CD "
                        xSql = xSql & "    , WH_週間発注入力2014.食材CD "
                        xSql = xSql & "    , WH_週間発注入力2014.業者食材CD "
                        xSql = xSql & "    , WH_週間発注入力2014.食材名 "
                        xSql = xSql & "    , WH_週間発注入力2014.食材ｶﾅ名 "
                        xSql = xSql & "    , WH_週間発注入力2014.規格 "
                        xSql = xSql & "    , WH_週間発注入力2014.入数 "
                        xSql = xSql & "    , WH_週間発注入力2014.仕入先CD "
                        xSql = xSql & "    , WH_週間発注入力2014.配送部門CD "
                        xSql = xSql & "    , WH_週間発注入力2014.仕入先名 "
                        xSql = xSql & "    , WH_週間発注入力2014.営業所CD "
                        xSql = xSql & "    , WH_週間発注入力2014.配送ﾊﾟﾀｰﾝCD "
                        xSql = xSql & "    , WH_週間発注入力2014.配送ﾊﾟﾀｰﾝ名称 "
                        xSql = xSql & "    , WH_週間発注入力2014.大分類CD "
                        xSql = xSql & "    , WH_週間発注入力2014.大分類名 "
                        xSql = xSql & "    , WH_週間発注入力2014.中分類CD "
                        xSql = xSql & "    , WH_週間発注入力2014.中分類名 "
                        xSql = xSql & "    , WH_週間発注入力2014.科目CD "
                        xSql = xSql & "    , WH_週間発注入力2014.発注分類CD "
                        xSql = xSql & "    , WH_週間発注入力2014.優先順位 "
                        xSql = xSql & "    , WH_週間発注入力2014.食材表示色指定 "
                        xSql = xSql & "    , WH_週間発注入力2014.開始日 "
                        xSql = xSql & "    , WH_週間発注入力2014.終了日 "
                        xSql = xSql & "    , WH_週間発注入力2014.発注量制限数 "
                        xSql = xSql & "    , WH_週間発注入力2014.週間発注量制限数 "
                        xSql = xSql & "    , WH_週間発注入力2014.小数発注 "
                        xSql = xSql & "    , WH_週間発注入力2014.発注単位 "
                        xSql = xSql & "    , WH_週間発注入力2014.単価単位 "
                        xSql = xSql & "    , WH_週間発注入力2014.発注単価 "
                        xSql = xSql & "    , WH_週間発注入力2014.単価 "
                        xSql = xSql & "    , WH_週間発注入力2014.基点日前日納品日 "
                        xSql = xSql & "    , WH_週間発注入力2014.納品日0 "
                        xSql = xSql & "    , WH_週間発注入力2014.納品日1 "
                        xSql = xSql & "    , WH_週間発注入力2014.納品日2 "
                        xSql = xSql & "    , WH_週間発注入力2014.納品日3 "
                        xSql = xSql & "    , WH_週間発注入力2014.納品日4 "
                        xSql = xSql & "    , WH_週間発注入力2014.納品日5 "
                        xSql = xSql & "    , WH_週間発注入力2014.納品日6 "
                        xSql = xSql & "    , WH_週間発注入力2014.更新ﾌﾗｸﾞ "
                        xSql = xSql & "    , WH_週間発注入力2014.摘要更新ﾌﾗｸﾞ "
                        xSql = xSql & "    , WH_週間発注入力2014.ﾕｰｻﾞID "
                        xSql = xSql & ") VALUES ( "
                    Else
                        xSql = xSql & ",( "
                    End If
                    
                    xSql = xSql & "      ? "  '作成日時
                    xSql = xSql & "    , ? "  'AspitID
                    xSql = xSql & "    , ? "  '企業CD
                    xSql = xSql & "    , ? "  '店舗CD
                    xSql = xSql & "    , ? "  '部門CD
                    xSql = xSql & "    , ? "  '基点日
                    xSql = xSql & "    , ? "  '指定科目CD
                    xSql = xSql & "    , ? "  '食材CD
                    xSql = xSql & "    , ? "  '業者食材CD
                    xSql = xSql & "    , ? "  '食材名
                    xSql = xSql & "    , ? "  '食材ｶﾅ名
                    xSql = xSql & "    , ? "  '規格
                    xSql = xSql & "    , ? "  '入数
                    xSql = xSql & "    , ? "  '仕入先CD
                    xSql = xSql & "    , ? "  '配送部門CD
                    xSql = xSql & "    , ? "  '仕入先名
                    xSql = xSql & "    , ? "  '営業所CD
                    xSql = xSql & "    , ? "  '配送ﾊﾟﾀｰﾝCD
                    xSql = xSql & "    , ? "  '配送ﾊﾟﾀｰﾝ名称
                    xSql = xSql & "    , ? "  '大分類CD
                    xSql = xSql & "    , ? "  '大分類名
                    xSql = xSql & "    , ? "  '中分類CD
                    xSql = xSql & "    , ? "  '中分類名
                    xSql = xSql & "    , ? "  '科目CD
                    xSql = xSql & "    , ? "  '発注分類CD
                    xSql = xSql & "    , ? "  '優先順位
                    xSql = xSql & "    , ? "  '食材表示色指定
                    xSql = xSql & "    , ? "  '開始日
                    xSql = xSql & "    , ? "  '終了日
                    xSql = xSql & "    , ? "  '発注量制限数
                    xSql = xSql & "    , ? "  '週間発注量制限数
                    xSql = xSql & "    , ? "  '小数発注
                    xSql = xSql & "    , ? "  '発注単位
                    xSql = xSql & "    , ? "  '単価単位
                    xSql = xSql & "    , ? "  '発注単価
                    xSql = xSql & "    , ? "  '単価
                    xSql = xSql & "    , ? "  '基点日前日納品日
                    xSql = xSql & "    , ? "  '納品日0
                    xSql = xSql & "    , ? "  '納品日1
                    xSql = xSql & "    , ? "  '納品日2
                    xSql = xSql & "    , ? "  '納品日3
                    xSql = xSql & "    , ? "  '納品日4
                    xSql = xSql & "    , ? "  '納品日5
                    xSql = xSql & "    , ? "  '納品日6
                    xSql = xSql & "    , ? "  '更新ﾌﾗｸﾞ
                    xSql = xSql & "    , ? "  '摘要更新ﾌﾗｸﾞ
                    xSql = xSql & "    , ? "  'ﾕｰｻﾞID
                    xSql = xSql & ")  "
                    
                    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)                              '作成日時
                    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)                               'AspitID
                    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)                            '企業CD
                    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)                          '店舗CD
                    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)                          '部門CD
                    Call xParameterList.AddVarchar(Request("strKitembi"), 10)                            '基点日
                    Call xParameterList.AddNumeric(Request("intShiteiKamokuCD"), 4, 0)                   '指定科目CD
                    Call xParameterList.AddVarchar(vArrShokuzaiData(0,xIdx_Shokuzai), 13)                '食材CD
                    If ISNULL(vArrShokuzaiData(1,xIdx_Shokuzai)) Then
                        '業者食材CDがNULLの場合、空文字で登録
                        Call xParameterList.AddVarchar("", 13)                                           '業者食材CD
                    Else
                        Call xParameterList.AddVarchar(vArrShokuzaiData(1,xIdx_Shokuzai), 13)            '業者食材CD
                    End If
                    Call xParameterList.AddVarchar(vArrShokuzaiData(2,xIdx_Shokuzai), 50)                '食材名
                    Call xParameterList.AddVarchar(vArrShokuzaiData(3,xIdx_Shokuzai), 50)                '食材ｶﾅ名
                    Call xParameterList.AddVarchar(vArrShokuzaiData(4,xIdx_Shokuzai), 20)                '規格
                    Call xParameterList.AddMoney(vArrShokuzaiData(5,xIdx_Shokuzai))                      '入数
                    If CLng(vArrShokuzaiData(12,xIdx_Shokuzai)) = 0 Then
                        Call xParameterList.AddNumeric(vArrShokuzaiData(11,xIdx_Shokuzai), 8, 0)         '仕入先CD
                        Call csMonitorLog("meisai_ajax.asp", "afInsertWH_HatchuNyuryokuKoshin2014-2")
                    Else
                        '配送部門の食材は0固定
                        Call xParameterList.AddNumeric(0, 8, 0)                                          '仕入先CD
                        Call csMonitorLog("meisai_ajax.asp", "afInsertWH_HatchuNyuryokuKoshin2014-3")
                    End If
                    Call xParameterList.AddNumeric(vArrShokuzaiData(12,xIdx_Shokuzai), 8, 0)             '配送部門CD
                    Call xParameterList.AddVarchar(vArrShokuzaiData(13,xIdx_Shokuzai), 50)               '仕入先名
                    Call xParameterList.AddNumeric(vHaisoPatternList_HaisoOK(4,xIdx_HaisoPattern), 8, 0) '営業所CD               【配送可能な配送パターン配列】
                    Call xParameterList.AddNumeric(vArrShokuzaiData(22,xIdx_Shokuzai), 4, 0)             '配送ﾊﾟﾀｰﾝCD
                    Call xParameterList.AddVarchar(vArrShokuzaiData(23,xIdx_Shokuzai), 50)               '配送ﾊﾟﾀｰﾝ名称
                    Call xParameterList.AddNumeric(vArrShokuzaiData(14,xIdx_Shokuzai), 4, 0)             '大分類CD
                    Call xParameterList.AddVarchar(vArrShokuzaiData(15,xIdx_Shokuzai), 50)               '大分類名
                    Call xParameterList.AddNumeric(vArrShokuzaiData(17,xIdx_Shokuzai), 4, 0)             '中分類CD
                    Call xParameterList.AddVarchar(vArrShokuzaiData(18,xIdx_Shokuzai), 50)               '中分類名
                    Call xParameterList.AddNumeric(vArrShokuzaiData(16,xIdx_Shokuzai), 4, 0)             '科目CD
                    Call xParameterList.AddNumeric(vArrShokuzaiData(19,xIdx_Shokuzai), 4, 0)             '発注分類CD
                    Call xParameterList.AddNumeric(vArrShokuzaiData(20,xIdx_Shokuzai), 4, 0)             '優先順位
                    Call xParameterList.AddVarchar(vArrShokuzaiData(21,xIdx_Shokuzai), 30)               '食材表示色指定
                    Call xParameterList.AddVarchar(vArrShokuzaiData(24,xIdx_Shokuzai), 10)               '開始日
                    Call xParameterList.AddVarchar(vArrShokuzaiData(25,xIdx_Shokuzai), 10)               '終了日
                    Call xParameterList.AddMoney(vArrShokuzaiData(38,xIdx_Shokuzai))                     '発注量制限数
                    Call xParameterList.AddMoney(vArrShokuzaiData(39,xIdx_Shokuzai))                     '週間発注量制限数
                    Call xParameterList.AddNumeric(vArrShokuzaiData(6,xIdx_Shokuzai), 1, 0)              '小数発注
                    Call xParameterList.AddVarchar(vArrShokuzaiData(7,xIdx_Shokuzai), 8)                 '発注単位
                    Call xParameterList.AddVarchar(vArrShokuzaiData(8,xIdx_Shokuzai), 8)                 '単価単位
                    Call xParameterList.AddMoney(vArrShokuzaiData(9,xIdx_Shokuzai))                      '発注単価
                    Call xParameterList.AddMoney(vArrShokuzaiData(10,xIdx_Shokuzai))                     '単価
                    Call xParameterList.AddNumeric(vHaisoPatternList_HaisoOK( 5,xIdx_HaisoPattern),2,0)  '基点日前日納品日      【配送可能な配送パターン配列】
                    Call xParameterList.AddNumeric(xNohinYobi(0),2,0)                                    '納品日0
                    Call xParameterList.AddNumeric(xNohinYobi(1),2,0)                                    '納品日1
                    Call xParameterList.AddNumeric(xNohinYobi(2),2,0)                                    '納品日2
                    Call xParameterList.AddNumeric(xNohinYobi(3),2,0)                                    '納品日3
                    Call xParameterList.AddNumeric(xNohinYobi(4),2,0)                                    '納品日4
                    Call xParameterList.AddNumeric(xNohinYobi(5),2,0)                                    '納品日5
                    Call xParameterList.AddNumeric(xNohinYobi(6),2,0)                                    '納品日6
                    Call xParameterList.AddNumeric(0, 1, 0)                                              '更新ﾌﾗｸﾞ
                    Call xParameterList.AddNumeric(0, 1, 0)                                              '摘要更新ﾌﾗｸﾞ
                    Call xParameterList.AddVarchar(Session("LogonID"), 8)                                'ﾕｰｻﾞID
                    
                    xSqlCount = xSqlCount + 1
                    
                    If xSqlCount = P_CON_MAX_INSERT_SQL_COUNT Then
                        'レスポンス対応（INSERTのSQL件数をカウント→最大件数に達したらまとめて実行する）
                        
                        'RECOMPILE無しに設定する
                        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
                        
                        Call csSQLMonitorLog("meisai_ajax.asp", "afInsertWH_HatchuNyuryokuKoshin2014", xSql, xParameterList)
                        
                        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"),apblnConst_DebugMode)
                        If xResultCode <> SQL_SUCCESS Then
                            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
                            Set xParameterList = Nothing
                            Exit Function
                        End If
                        
                        xParameterList.Clear
                        xSql = ""
                        xSqlCount = 0
                        
                    End If
                End If
            End If
        Next 'xIdx_Shokuzai
    Next 'xIdx_HaisoPattern
    
    If xSql <> "" Then
        '実行していない残りのINSERT分を実行
        
        'RECOMPILE無しに設定する
        xParameterList.RecompileOption = G_CON_RECOMPILE_NONE
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afInsertWH_HatchuNyuryokuKoshin2014", xSql, xParameterList)
        
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"),apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If
        
    End If
    
    
    afInsertWH_HatchuNyuryokuKoshin2014 = True
End Function

'************************************************************************
'*  関数名      : afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork
'*  機能概要    : WH_発注入力更新2014内の発注実績項目、摘要関連項目を更新する
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 15.9.25  発注データが無いと摘要リンクが表示されない不具合に対応 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.1.28  検索処理時のレスポンス対応 by 森川
'*              : Rev 16.2.2   検索処理時のレスポンス対応_2 by 森川
'*              : Rev 16.2.8   検索処理時のレスポンス対応_3、前週累計発注量が計算されない不具合等対応 by 森川
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】検索時発注量関連の更新と発注締済関連の更新を分割・前週実績の更新を仕入伝票データと振替データで分割 by 吉村
'*              : Rev.17.12.4  【保守対応】タイムアウト対応(afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork インデックス指定) by tamura
'*              : Rev 21.8.12  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
Function afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork()
    Dim xSql
    Dim xTempCnt
    Dim xIdx
    Dim xResultCode
    
    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList
    Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork1")
    
    For xIdx = 0 To 6
        xParameterList.Clear()
        '【検索時発注量】
        xSql = ""
        xSql = xSql & "UPDATE WH_週間発注入力2014  "
        xSql = xSql & "SET "
        xSql = xSql & "    WH_週間発注入力2014.検索時発注量" & xIdx & " = ISNULL(WK_発注入力.発注数量, 0) "
        xSql = xSql & "    , WH_週間発注入力2014.発注量"     & xIdx & " = ISNULL(WK_発注入力.発注数量, 0) "
        xSql = xSql & "    , WH_週間発注入力2014.摘要CD"     & xIdx & " = ISNULL(WK_発注入力.摘要CD, 0)  "
        xSql = xSql & "    , WH_週間発注入力2014.摘要文言"   & xIdx & " = ISNULL(WK_発注入力.摘要文言, '')  "
        xSql = xSql & "    , WH_週間発注入力2014.当週累計発注量         = WH_週間発注入力2014.当週累計発注量 + ISNULL(WK_発注入力.発注数量, 0) "
        xSql = xSql & "    , WH_週間発注入力2014.当週累計発注金額       = WH_週間発注入力2014.当週累計発注金額 + ROUND(ISNULL(WK_発注入力.発注数量, 0) * 入数 * 単価 + 0.49, 0) "
        
        xSql = xSql & "FROM WH_週間発注入力2014  "
        
        xSql = xSql & "    LEFT JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              H_発注F.企業CD "
        xSql = xSql & "            , H_発注F.店舗CD "
        xSql = xSql & "            , H_発注F.部門CD "
        xSql = xSql & "            , H_発注F.納品日 "
        xSql = xSql & "            , H_発注F.科目CD "
        xSql = xSql & "            , H_発注F.企業食材CD "
        xSql = xSql & "            , H_発注F.仕入先CD  "
        xSql = xSql & "            , H_発注F.本部配送部門CD "
        xSql = xSql & "            , H_発注F.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "            , H_発注F.発注締ﾌﾗｸﾞ "
        xSql = xSql & "            , H_発注F.ID "
        xSql = xSql & "            , H_発注F.発注数量  "
        xSql = xSql & "            , H_発注F.摘要CD "
        xSql = xSql & "            , H_発注F.摘要文言 "
        xSql = xSql & "        FROM H_発注F "
        xSql = xSql & "            LEFT JOIN M_摘要名称 WITH(NOLOCK) "
        xSql = xSql & "                ON M_摘要名称.企業CD = H_発注F.企業CD  "
        xSql = xSql & "                AND M_摘要名称.仕入先CD = H_発注F.仕入先CD  "
        xSql = xSql & "                AND M_摘要名称.摘要CD = H_発注F.摘要CD "
        xSql = xSql & "    ) AS WK_発注入力  "
        xSql = xSql & "        ON WK_発注入力.企業CD = WH_週間発注入力2014.企業CD  "
        xSql = xSql & "        AND WK_発注入力.店舗CD = WH_週間発注入力2014.店舗CD  "
        xSql = xSql & "        AND WK_発注入力.部門CD = WH_週間発注入力2014.部門CD  "
        xSql = xSql & "        AND WK_発注入力.納品日 = ? "
        xSql = xSql & "        AND WK_発注入力.科目CD = CASE "
        xSql = xSql & "                                    WHEN WH_週間発注入力2014.指定科目CD = WH_週間発注入力2014.科目CD  "
        xSql = xSql & "                                    THEN 0  "
        xSql = xSql & "                                    ELSE WH_週間発注入力2014.指定科目CD  "
        xSql = xSql & "                                 END "
        xSql = xSql & "        AND WK_発注入力.企業食材CD = WH_週間発注入力2014.食材CD  "
        xSql = xSql & "        AND WK_発注入力.仕入先CD = WH_週間発注入力2014.仕入先CD  "
        xSql = xSql & "        AND WK_発注入力.本部配送部門CD = WH_週間発注入力2014.配送部門CD "
        xSql = xSql & "        AND WK_発注入力.配送ﾊﾟﾀｰﾝCD = WH_週間発注入力2014.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "        AND WK_発注入力.納品日 >= WH_週間発注入力2014.開始日 "
        xSql = xSql & "        AND WK_発注入力.納品日 < WH_週間発注入力2014.終了日 "
        xSql = xSql & "        AND WK_発注入力.発注締ﾌﾗｸﾞ = 0  "
        
        Call xParameterList.AddVarchar(Format(DateAdd("d",xIdx,Request("strKitembi")),"yyyy/mm/dd"), 10)    '納品日
        
        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_週間発注入力2014.作成日時 = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
        
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork1", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        
        
        xParameterList.Clear()
        '【発注締済】
        xSql = ""
        xSql = xSql & "UPDATE WH_週間発注入力2014  "
        xSql = xSql & "SET "
        xSql = xSql & "    WH_週間発注入力2014.発注締済量" & xIdx & " = ISNULL(WK_発注締済.発注数量, 0) "
        xSql = xSql & "    , WH_週間発注入力2014.当週累計発注締済量     = WH_週間発注入力2014.当週累計発注締済量 + ISNULL(WK_発注締済.発注数量, 0) "
        xSql = xSql & "    , WH_週間発注入力2014.当週累計発注締済金額   = WH_週間発注入力2014.当週累計発注締済金額 + ROUND(ISNULL(WK_発注締済.発注数量, 0) * 入数 * 単価 + 0.49, 0) "
        
        If CLng(apShimeJikiKubun) = 0 Then
            '発注データをプールする設定かつ締済みのデータがある場合は該当納品日は入力不可(0)とする。
            xSql = xSql & "    , WH_週間発注入力2014.納品日" & xIdx & " = CASE  "
            xSql = xSql & "                                                   WHEN WH_週間発注入力2014.納品日" & xIdx & " = -1 THEN -1  "
            xSql = xSql & "                                                   WHEN ISNULL(WK_発注締済.発注数量, 0) = 0 THEN WH_週間発注入力2014.納品日" & xIdx
            xSql = xSql & "                                                   ELSE 0  "
            xSql = xSql & "                                               END "
            Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork2")
        End If
        
        xSql = xSql & "FROM WH_週間発注入力2014  "
        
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
        xSql = xSql & "            , 発注締ﾌﾗｸﾞ "
        xSql = xSql & "            , SUM(発注数量) AS 発注数量  "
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
        xSql = xSql & "            , 発注締ﾌﾗｸﾞ "
        xSql = xSql & "    ) AS WK_発注締済  "
        xSql = xSql & "        ON WK_発注締済.企業CD = WH_週間発注入力2014.企業CD  "
        xSql = xSql & "        AND WK_発注締済.店舗CD = WH_週間発注入力2014.店舗CD  "
        xSql = xSql & "        AND WK_発注締済.部門CD = WH_週間発注入力2014.部門CD  "
        xSql = xSql & "        AND WK_発注締済.納品日 = ? "
        xSql = xSql & "        AND WK_発注締済.科目CD = CASE "
        xSql = xSql & "                                    WHEN WH_週間発注入力2014.指定科目CD = WH_週間発注入力2014.科目CD  "
        xSql = xSql & "                                    THEN 0  "
        xSql = xSql & "                                    ELSE WH_週間発注入力2014.指定科目CD  "
        xSql = xSql & "                                 END "
        xSql = xSql & "        AND WK_発注締済.企業食材CD = WH_週間発注入力2014.食材CD  "
        xSql = xSql & "        AND WK_発注締済.仕入先CD = WH_週間発注入力2014.仕入先CD  "
        xSql = xSql & "        AND WK_発注締済.本部配送部門CD = WH_週間発注入力2014.配送部門CD "
        xSql = xSql & "        AND WK_発注締済.配送ﾊﾟﾀｰﾝCD = WH_週間発注入力2014.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "        AND WK_発注締済.納品日 >= WH_週間発注入力2014.開始日 "
        xSql = xSql & "        AND WK_発注締済.納品日 < WH_週間発注入力2014.終了日 "
        xSql = xSql & "        AND WK_発注締済.発注締ﾌﾗｸﾞ = 1  "
        
        Call xParameterList.AddVarchar(Format(DateAdd("d",xIdx,Request("strKitembi")),"yyyy/mm/dd"), 10)    '納品日
        
        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_週間発注入力2014.作成日時 = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
        
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork1-2", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If
        
        
        
        '他配送ﾊﾟﾀｰﾝの発注量を更新（レスポンス対応のためafUpdateWH_HatchuNyuryokuKoshin2014_CreateWork1のSQLから分離）
        xParameterList.Clear()
        xSql = ""
        xSql = xSql & "UPDATE WH_週間発注入力2014  "
        xSql = xSql & "SET "
        xSql = xSql & "    WH_週間発注入力2014.他配送_当週累計発注量  = WH_週間発注入力2014.他配送_当週累計発注量 + ISNULL(WK_全配送ﾊﾟﾀｰﾝ発注量.発注数量, 0) - (WH_週間発注入力2014.発注量" & xIdx & " + WH_週間発注入力2014.発注締済量" & xIdx & ")"
        xSql = xSql & " FROM WH_週間発注入力2014  "
        
        '【全配送ﾊﾟﾀｰﾝ発注量】
        xSql = xSql & "    INNER JOIN (  "
        xSql = xSql & "        SELECT "
        xSql = xSql & "              企業CD "
        xSql = xSql & "            , 店舗CD "
        xSql = xSql & "            , 部門CD "
        xSql = xSql & "            , 納品日 "
        xSql = xSql & "            , 科目CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & "            , 本部配送部門CD "
        xSql = xSql & "            , SUM(発注数量) AS 発注数量  "
        xSql = xSql & "        FROM H_発注F "
        xSql = xSql & "        GROUP BY "
        xSql = xSql & "            企業CD "
        xSql = xSql & "            , 店舗CD "
        xSql = xSql & "            , 部門CD "
        xSql = xSql & "            , 納品日 "
        xSql = xSql & "            , 科目CD "
        xSql = xSql & "            , 企業食材CD "
        xSql = xSql & "            , 本部配送部門CD "
        xSql = xSql & "    ) AS WK_全配送ﾊﾟﾀｰﾝ発注量  "
        xSql = xSql & "        ON WK_全配送ﾊﾟﾀｰﾝ発注量.企業CD = WH_週間発注入力2014.企業CD  "
        xSql = xSql & "        AND WK_全配送ﾊﾟﾀｰﾝ発注量.店舗CD = WH_週間発注入力2014.店舗CD  "
        xSql = xSql & "        AND WK_全配送ﾊﾟﾀｰﾝ発注量.部門CD = WH_週間発注入力2014.部門CD  "
        xSql = xSql & "        AND WK_全配送ﾊﾟﾀｰﾝ発注量.納品日 = ? "
        xSql = xSql & "        AND WK_全配送ﾊﾟﾀｰﾝ発注量.科目CD = CASE "
        xSql = xSql & "                                    WHEN WH_週間発注入力2014.指定科目CD = WH_週間発注入力2014.科目CD  "
        xSql = xSql & "                                    THEN 0  "
        xSql = xSql & "                                    ELSE WH_週間発注入力2014.指定科目CD  "
        xSql = xSql & "                                 END "
        xSql = xSql & "        AND WK_全配送ﾊﾟﾀｰﾝ発注量.企業食材CD = WH_週間発注入力2014.食材CD  "
        xSql = xSql & "        AND WK_全配送ﾊﾟﾀｰﾝ発注量.本部配送部門CD = WH_週間発注入力2014.配送部門CD "
        
        Call xParameterList.AddVarchar(Format(DateAdd("d",xIdx,Request("strKitembi")),"yyyy/mm/dd"), 10)    '納品日
        
        xSql = xSql & "WHERE "
        xSql = xSql & "    WH_週間発注入力2014.作成日時 = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
        xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
        
        Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
        Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
        Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
        
        Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork1_2", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set xParameterList = Nothing
            Exit Function
        End If
        
    Next
    
    
    '基点日の前日発注量を更新
    Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork3")
    xParameterList.Clear()
    xSql = ""
    xSql = xSql & "UPDATE WH_週間発注入力2014  "
    xSql = xSql & "SET "
    xSql = xSql & "      WH_週間発注入力2014.基点日前日発注量       = ISNULL(WK_基点日前日発注量.発注数量, 0) "
    xSql = xSql & "    , WH_週間発注入力2014.基点日前日発注締済量   = ISNULL(WK_基点日前日発注締済量.発注締済数量, 0) "
    xSql = xSql & "FROM WH_週間発注入力2014  "
    
    '【基点日前日発注量】
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              H_発注F.企業CD "
    xSql = xSql & "            , H_発注F.店舗CD "
    xSql = xSql & "            , H_発注F.部門CD "
    xSql = xSql & "            , H_発注F.納品日 "
    xSql = xSql & "            , H_発注F.科目CD "
    xSql = xSql & "            , H_発注F.企業食材CD "
    xSql = xSql & "            , H_発注F.仕入先CD  "
    xSql = xSql & "            , H_発注F.本部配送部門CD "
    xSql = xSql & "            , H_発注F.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , H_発注F.発注締ﾌﾗｸﾞ "
    xSql = xSql & "            , H_発注F.発注数量  "
    xSql = xSql & "        FROM H_発注F WITH(NOLOCK) "
    xSql = xSql & "    ) AS WK_基点日前日発注量  "
    xSql = xSql & "        ON WK_基点日前日発注量.企業CD = WH_週間発注入力2014.企業CD  "
    xSql = xSql & "        AND WK_基点日前日発注量.店舗CD = WH_週間発注入力2014.店舗CD  "
    xSql = xSql & "        AND WK_基点日前日発注量.部門CD = WH_週間発注入力2014.部門CD  "
    xSql = xSql & "        AND WK_基点日前日発注量.納品日 = ? "
    xSql = xSql & "        AND WK_基点日前日発注量.科目CD = CASE "
    xSql = xSql & "                                            WHEN WH_週間発注入力2014.指定科目CD = WH_週間発注入力2014.科目CD  "
    xSql = xSql & "                                            THEN 0  "
    xSql = xSql & "                                            ELSE WH_週間発注入力2014.指定科目CD  "
    xSql = xSql & "                                         END "
    xSql = xSql & "        AND WK_基点日前日発注量.企業食材CD = WH_週間発注入力2014.食材CD  "
    xSql = xSql & "        AND WK_基点日前日発注量.仕入先CD = WH_週間発注入力2014.仕入先CD  "
    xSql = xSql & "        AND WK_基点日前日発注量.本部配送部門CD = WH_週間発注入力2014.配送部門CD "
    xSql = xSql & "        AND WK_基点日前日発注量.配送ﾊﾟﾀｰﾝCD = WH_週間発注入力2014.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        AND WK_基点日前日発注量.納品日 >= WH_週間発注入力2014.開始日 "
    xSql = xSql & "        AND WK_基点日前日発注量.納品日 < WH_週間発注入力2014.終了日 "
    xSql = xSql & "        AND WK_基点日前日発注量.発注締ﾌﾗｸﾞ = 0  "
    
    Call xParameterList.AddVarchar(Format(DateAdd("d",-1,Request("strKitembi")),"yyyy/mm/dd"), 10)    '納品日
    
    '【基点日前日発注締済量】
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
    xSql = xSql & "            , 発注締ﾌﾗｸﾞ "
    xSql = xSql & "            , SUM(発注数量) AS 発注締済数量  "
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
    xSql = xSql & "            , 発注締ﾌﾗｸﾞ "
    xSql = xSql & "    ) AS WK_基点日前日発注締済量  "
    xSql = xSql & "        ON WK_基点日前日発注締済量.企業CD = WH_週間発注入力2014.企業CD  "
    xSql = xSql & "        AND WK_基点日前日発注締済量.店舗CD = WH_週間発注入力2014.店舗CD  "
    xSql = xSql & "        AND WK_基点日前日発注締済量.部門CD = WH_週間発注入力2014.部門CD  "
    xSql = xSql & "        AND WK_基点日前日発注締済量.納品日 = ? "
    xSql = xSql & "        AND WK_基点日前日発注締済量.科目CD = CASE "
    xSql = xSql & "                                                WHEN WH_週間発注入力2014.指定科目CD = WH_週間発注入力2014.科目CD  "
    xSql = xSql & "                                                THEN 0  "
    xSql = xSql & "                                                ELSE WH_週間発注入力2014.指定科目CD  "
    xSql = xSql & "                                             END "
    xSql = xSql & "        AND WK_基点日前日発注締済量.企業食材CD = WH_週間発注入力2014.食材CD  "
    xSql = xSql & "        AND WK_基点日前日発注締済量.仕入先CD = WH_週間発注入力2014.仕入先CD  "
    xSql = xSql & "        AND WK_基点日前日発注締済量.本部配送部門CD = WH_週間発注入力2014.配送部門CD "
    xSql = xSql & "        AND WK_基点日前日発注締済量.配送ﾊﾟﾀｰﾝCD = WH_週間発注入力2014.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "        AND WK_基点日前日発注締済量.納品日 >= WH_週間発注入力2014.開始日 "
    xSql = xSql & "        AND WK_基点日前日発注締済量.納品日 < WH_週間発注入力2014.終了日 "
    xSql = xSql & "        AND WK_基点日前日発注締済量.発注締ﾌﾗｸﾞ = 1  "
    
    Call xParameterList.AddVarchar(Format(DateAdd("d",-1,Request("strKitembi")),"yyyy/mm/dd"), 10)    '納品日
    
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_週間発注入力2014.作成日時 = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.基点日前日納品日 <> -1 "
    
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork2", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '前週実績を更新
    '※発注データをプールする企業の場合は前週累計発注量として、
    '  発注データをプールしない企業の場合は前週累計発注締済量として、
    '  表示するため常に値は取得する
    
    Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork4")
    Dim xLastWeekFrom   '前週累計From
    Dim xLastWeekTo     '前週累計To
    xLastWeekFrom = Format(DateAdd("d",-7,Request("strKitembi")),"yyyy/mm/dd")
    xLastWeekTo   = Format(DateAdd("d",-1,Request("strKitembi")),"yyyy/mm/dd")
    
    xParameterList.Clear()
    'まずは仕入伝票データで更新
    xSql = ""
    xSql = xSql & "UPDATE WH_週間発注入力2014  "
    xSql = xSql & "SET "
    xSql = xSql & "      WH_週間発注入力2014.前週累計発注締済量 = ISNULL(TMP_仕入伝票.発注数量, 0) "
    xSql = xSql & "    , WH_週間発注入力2014.前週累計発注締済金額 = ISNULL(TMP_仕入伝票.店舗仕入金額, 0)"
    xSql = xSql & "FROM WH_週間発注入力2014  "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              S_仕入伝票HF.企業CD "
    xSql = xSql & "            , S_仕入伝票HF.店舗CD "
    xSql = xSql & "            , S_仕入伝票HF.部門CD "
    xSql = xSql & "            , S_仕入伝票HF.科目CD "
    xSql = xSql & "            , S_仕入伝票MF.企業食材CD "
    xSql = xSql & "            , SUM(  "
    xSql = xSql & "                CASE S_仕入伝票HF.伝票区分  "
    xSql = xSql & "                    WHEN 1 THEN - 1 * S_仕入伝票MF.仕入数量  "
    xSql = xSql & "                    ELSE S_仕入伝票MF.仕入数量  "
    xSql = xSql & "                    END "
    xSql = xSql & "            ) AS 発注数量 "
    xSql = xSql & "            , SUM(  "
    xSql = xSql & "                CASE S_仕入伝票HF.伝票区分  "
    xSql = xSql & "                    WHEN 1 THEN - 1 * S_仕入伝票MF.店舗仕入金額  "
    xSql = xSql & "                    ELSE S_仕入伝票MF.店舗仕入金額  "
    xSql = xSql & "                    END "
    xSql = xSql & "            ) AS 店舗仕入金額  "
    xSql = xSql & "        FROM S_仕入伝票HF WITH(NOLOCK,INDEX([IDX_S_仕入伝票HF5])) "
    xSql = xSql & "            INNER LOOP JOIN S_仕入伝票MF WITH(NOLOCK, INDEX([PK_S_仕入伝票MF])) "
    xSql = xSql & "                ON S_仕入伝票MF.企業CD = S_仕入伝票HF.企業CD  "
    xSql = xSql & "                AND S_仕入伝票MF.企業伝票番号 = S_仕入伝票HF.企業伝票番号  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            S_仕入伝票HF.仕入日 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(xLastWeekFrom, 10)   '前週From
    Call xParameterList.AddVarchar(xLastWeekTo, 10)     '前週To
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            S_仕入伝票HF.企業CD "
    xSql = xSql & "            , S_仕入伝票HF.店舗CD "
    xSql = xSql & "            , S_仕入伝票HF.部門CD "
    xSql = xSql & "            , S_仕入伝票HF.科目CD "
    xSql = xSql & "            , S_仕入伝票MF.企業食材CD "
    xSql = xSql & "    ) TMP_仕入伝票  "
    xSql = xSql & "        ON TMP_仕入伝票.企業CD = WH_週間発注入力2014.企業CD  "
    xSql = xSql & "        AND TMP_仕入伝票.店舗CD = WH_週間発注入力2014.店舗CD  "
    xSql = xSql & "        AND TMP_仕入伝票.部門CD = WH_週間発注入力2014.部門CD  "
    xSql = xSql & "        AND TMP_仕入伝票.科目CD = CASE "
    xSql = xSql & "                                      WHEN WH_週間発注入力2014.指定科目CD = 0  "
    xSql = xSql & "                                      THEN WH_週間発注入力2014.科目CD  "
    xSql = xSql & "                                      ELSE WH_週間発注入力2014.指定科目CD  "
    xSql = xSql & "                                  END "
    xSql = xSql & "        AND TMP_仕入伝票.企業食材CD = WH_週間発注入力2014.食材CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_週間発注入力2014.作成日時 = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
    
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork3", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    xParameterList.Clear()
    '次に振替データを加算
    xSql = ""
    xSql = xSql & "UPDATE WH_週間発注入力2014  "
    xSql = xSql & "SET "
    xSql = xSql & "      WH_週間発注入力2014.前週累計発注締済量 = WH_週間発注入力2014.前週累計発注締済量 "
    xSql = xSql & "                                                 + CASE WHEN "
    xSql = xSql & "                                                    ( TMP_振替データ.振替先店舗CD = WH_週間発注入力2014.店舗CD AND TMP_振替データ.振替先部門CD = WH_週間発注入力2014.部門CD)"
    xSql = xSql & "                                                        THEN 1"
    xSql = xSql & "                                                        ELSE -1 "
    xSql = xSql & "                                                   END * ISNULL(TMP_振替データ.振替数量 ,0) "
    xSql = xSql & "    , WH_週間発注入力2014.前週累計発注締済金額 = WH_週間発注入力2014.前週累計発注締済金額"
    xSql = xSql & "                                                 + CASE WHEN "
    xSql = xSql & "                                                    ( TMP_振替データ.振替先店舗CD = WH_週間発注入力2014.店舗CD AND TMP_振替データ.振替先部門CD = WH_週間発注入力2014.部門CD)"
    xSql = xSql & "                                                        THEN 1"
    xSql = xSql & "                                                        ELSE -1"
    xSql = xSql & "                                                   END * ISNULL(TMP_振替データ.振替金額 ,0) "
    xSql = xSql & "FROM WH_週間発注入力2014  "
    xSql = xSql & "    LEFT JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              G_振替F.企業CD "
    xSql = xSql & "            , G_振替F.振替先店舗CD "
    xSql = xSql & "            , G_振替F.振替先部門CD "
    xSql = xSql & "            , G_振替F.振替元店舗CD "
    xSql = xSql & "            , G_振替F.振替元部門CD "
    xSql = xSql & "            , G_振替F.科目CD "
    xSql = xSql & "            , G_振替F.企業食材CD "
    xSql = xSql & "            , SUM(G_振替F.振替数量) AS 振替数量 "
    xSql = xSql & "            , SUM(G_振替F.振替金額) AS 振替金額  "
    xSql = xSql & "        FROM G_振替F WITH(NOLOCK) "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            G_振替F.振替日 BETWEEN ? AND ? "
    Call xParameterList.AddVarchar(xLastWeekFrom, 10)   '前週From
    Call xParameterList.AddVarchar(xLastWeekTo, 10)     '前週To
    xSql = xSql & "         AND ("
    xSql = xSql & "              G_振替F.振替先店舗CD <> G_振替F.振替元店舗CD"
    xSql = xSql & "              OR G_振替F.振替先部門CD <> G_振替F.振替元部門CD"
    xSql = xSql & "         )"
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "            G_振替F.企業CD "
    xSql = xSql & "            , G_振替F.振替先店舗CD "
    xSql = xSql & "            , G_振替F.振替先部門CD "
    xSql = xSql & "            , G_振替F.振替元店舗CD "
    xSql = xSql & "            , G_振替F.振替元部門CD "
    xSql = xSql & "            , G_振替F.科目CD "
    xSql = xSql & "            , G_振替F.企業食材CD "
    xSql = xSql & "    ) TMP_振替データ  "
    xSql = xSql & "        ON TMP_振替データ.企業CD = WH_週間発注入力2014.企業CD  "
    xSql = xSql & "        AND ("
    xSql = xSql & "         (TMP_振替データ.振替先店舗CD = WH_週間発注入力2014.店舗CD AND TMP_振替データ.振替先部門CD = WH_週間発注入力2014.部門CD)"
    xSql = xSql & "         OR (TMP_振替データ.振替元店舗CD = WH_週間発注入力2014.店舗CD AND TMP_振替データ.振替元部門CD = WH_週間発注入力2014.部門CD)"
    xSql = xSql & "        )"
    xSql = xSql & "        AND TMP_振替データ.科目CD = CASE "
    xSql = xSql & "                                    WHEN WH_週間発注入力2014.指定科目CD = 0 "
    xSql = xSql & "                                    THEN WH_週間発注入力2014.科目CD  "
    xSql = xSql & "                                    ELSE WH_週間発注入力2014.指定科目CD  "
    xSql = xSql & "                                END "
    xSql = xSql & "        AND TMP_振替データ.企業食材CD = WH_週間発注入力2014.食材CD  "
    
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_週間発注入力2014.作成日時 = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
    
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork3-2", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    
    
    '適用区分を更新
    Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork5")
    xParameterList.Clear()
    xSql = ""
    xSql = xSql & "UPDATE WH_週間発注入力2014  "
    xSql = xSql & "SET "
    xSql = xSql & "    WH_週間発注入力2014.摘要区分 = ISNULL(WK_摘要管理.摘要区分, 0)  "
    xSql = xSql & "FROM "
    xSql = xSql & "    WH_週間発注入力2014  "
    xSql = xSql & "    LEFT JOIN (SELECT 企業CD, 仕入先CD, 摘要区分 FROM M_摘要管理 WITH(NOLOCK)) AS WK_摘要管理  "
    xSql = xSql & "        ON WK_摘要管理.企業CD = WH_週間発注入力2014.企業CD  "
    xSql = xSql & "        AND WK_摘要管理.仕入先CD = WH_週間発注入力2014.仕入先CD  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_週間発注入力2014.作成日時 = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
    
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)             '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork4", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    afUpdateWH_HatchuNyuryokuKoshin2014_CreateWork = True
    
End Function

'************************************************************************
'*  関数名      : afPrepareDisplayMeisai
'*  機能概要    : 明細部の表示前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'************************************************************************
Function afPrepareDisplayMeisai()
    '発注基本マスタ情報を取得
    If Not afGetM_HatchuControl() Then
        Exit Function
    End If
    
    '摘要管理マスタ情報を取得
    If Not afGetM_TekiyoKanri() Then
        Exit Function
    End If
    
    '企業修正マスタ情報を取得
    If Not afGetM_KigyoShusei() Then
        Exit Function
    End If
    
    '曜日色区分取得
    If Not afGetWeekDayColorDivision() Then
        Exit Function
    End If
    
    afPrepareDisplayMeisai = True
End Function

'************************************************************************
'*  関数名      : afGetM_HatchuControl
'*  機能概要    : 発注基本マスタ情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_HatchuControl(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_TekiyoKanri()
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetM_TekiyoKanri = False
    Call csMonitorLog("meisai_ajax.asp", "afGetM_TekiyoKanri")
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & "FROM M_摘要管理 AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    xSql = xSql & "    AND M.摘要区分 <> 0"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetM_TekiyoKanri", xSql, xParameterList)
    xResultCode = cfIsExistData_CPT(xSql, xParameterList,"afGetM_TekiyoKanri(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetM_KigyoShusei()
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTable()
    Dim xResultCode
    
    afGetM_KigyoShusei = False
    Call csMonitorLog("meisai_ajax.asp", "afGetM_KigyoShusei")
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    M.食の安心情報ｻｰﾋﾞｽ使用区分 "
    xSql = xSql & "FROM M_企業修正 AS M WITH (NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M.企業CD = ? "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetM_KigyoShusei", xSql, xParameterList)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, xTempTable, "afGetM_KigyoShusei(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
'*  関数名      : afGetWorkData
'*  機能概要    : ワークデータ取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.2.8   前週累計発注量が計算されない不具合等対応 by 森川
'*              : Rev 21.8.12  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
Function afGetWorkData()
    Dim xSql
    Dim xSql_From
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTable()
    Dim xPageHoukou         '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
    Dim xMaxCount           'データ表示件数
    Dim xResultCode
    
    Call csMonitorLog("meisai_ajax.asp", "afGetWorkData1")
    
    xPageHoukou   = cfRequestToCLng("intMeisai_PageHoukou",0)
    xMaxCount     = cfRequestToCLng("intMeisai_MaxCount",10)
    aplngRcdNumber= cfRequestToCLng("lngMeisai_RcdNumber",0)
    
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "     CASE  "
    xSql = xSql & "        WHEN W.摘要CD0 <> 0  "
    xSql = xSql & "          OR W.摘要CD1 <> 0  "
    xSql = xSql & "          OR W.摘要CD2 <> 0  "
    xSql = xSql & "          OR W.摘要CD3 <> 0  "
    xSql = xSql & "          OR W.摘要CD4 <> 0  "
    xSql = xSql & "          OR W.摘要CD5 <> 0  "
    xSql = xSql & "          OR W.摘要CD6 <> 0  "
    xSql = xSql & "          OR W.摘要文言0 <> ''  "
    xSql = xSql & "          OR W.摘要文言1 <> ''  "
    xSql = xSql & "          OR W.摘要文言2 <> ''  "
    xSql = xSql & "          OR W.摘要文言3 <> ''  "
    xSql = xSql & "          OR W.摘要文言4 <> ''  "
    xSql = xSql & "          OR W.摘要文言5 <> ''  "
    xSql = xSql & "          OR W.摘要文言6 <> ''  "
    xSql = xSql & "        THEN '有'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS 摘要 "                ' 0
    xSql = xSql & "    , W.食材名 + CASE ISNULL(W.規格, '')  "
    xSql = xSql & "                 WHEN '' THEN ''  "
    xSql = xSql & "                 ELSE '【' + W.規格 + '】'  "
    xSql = xSql & "                 END    AS '食材名【規格】' "    ' 1
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "    , W.入数 "
    xSql = xSql & "    , W.納品日0 "
    xSql = xSql & "    , W.納品日1 "                                ' 5
    xSql = xSql & "    , W.納品日2 "
    xSql = xSql & "    , W.納品日3 "
    xSql = xSql & "    , W.納品日4 "
    xSql = xSql & "    , W.納品日5 "
    xSql = xSql & "    , W.納品日6 "                                '10
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN W.検索時発注量0 <> W.発注量0  "
    xSql = xSql & "        THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS '＊マーク0' "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN W.検索時発注量1 <> W.発注量1  "
    xSql = xSql & "        THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS '＊マーク1' "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN W.検索時発注量2 <> W.発注量2  "
    xSql = xSql & "        THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS '＊マーク2' "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN W.検索時発注量3 <> W.発注量3  "
    xSql = xSql & "        THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS '＊マーク3' "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN W.検索時発注量4 <> W.発注量4  "
    xSql = xSql & "        THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS '＊マーク4' "         '15
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN W.検索時発注量5 <> W.発注量5  "
    xSql = xSql & "        THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS '＊マーク5' "
    xSql = xSql & "    , CASE  "
    xSql = xSql & "        WHEN W.検索時発注量6 <> W.発注量6  "
    xSql = xSql & "        THEN '＊'  "
    xSql = xSql & "        ELSE ''  "
    xSql = xSql & "        END             AS '＊マーク6' "
    xSql = xSql & "    , W.基点日前日発注量"
    xSql = xSql & "    , W.発注量0 "
    xSql = xSql & "    , W.発注量1 "                                '20
    xSql = xSql & "    , W.発注量2 "
    xSql = xSql & "    , W.発注量3 "
    xSql = xSql & "    , W.発注量4 "
    xSql = xSql & "    , W.発注量5 "
    xSql = xSql & "    , W.発注量6 "                                '25
    If CLng(apShimeJikiKubun) = 1 And cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
        '発注量をプールしない企業の場合（明細を2段表示する場合）
        xSql = xSql & "    , W.当週累計発注量 "
        xSql = xSql & "    , W.当週累計発注金額 "
        xSql = xSql & "    , W.前週累計発注量 "
        xSql = xSql & "    , W.前週累計発注金額 "
    Else
        '発注量をプールする企業の場合（明細を1段表示する場合）
        '→（当週／前週累計発注量 + 当週／前週累計発注締済量） を当週／前週累計数量として表示する（金額も同様）
        xSql = xSql & "    , W.当週累計発注量 + W.当週累計発注締済量 AS 当週累計発注量 "
        xSql = xSql & "    , W.当週累計発注金額 + W.当週累計発注締済金額 AS 当週累計発注金額 "
        xSql = xSql & "    , W.前週累計発注量 + W.前週累計発注締済量 AS 前週累計発注量 "
        xSql = xSql & "    , W.前週累計発注金額 + W.前週累計発注締済金額 AS 前週累計発注金額 "
    End If
    xSql = xSql & "    , W.発注単位 "                               '30
    xSql = xSql & "    , W.発注単価 "
    xSql = xSql & "    , W.単価単位 "
    xSql = xSql & "    , W.単価 "
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.大分類名 "                               '35
    xSql = xSql & "    , W.中分類名  "
    xSql = xSql & "    , W.食材CD "
    xSql = xSql & "     "
    xSql = xSql & "    , W.基点日前日発注締済量 "
    xSql = xSql & "    , W.発注締済量0 "
    xSql = xSql & "    , W.発注締済量1 "                            '40
    xSql = xSql & "    , W.発注締済量2 "
    xSql = xSql & "    , W.発注締済量3 "
    xSql = xSql & "    , W.発注締済量4 "
    xSql = xSql & "    , W.発注締済量5 "
    xSql = xSql & "    , W.発注締済量6 "                            '45
    xSql = xSql & "    , W.当週累計発注締済量 "
    xSql = xSql & "    , W.当週累計発注締済金額 "
    xSql = xSql & "    , W.前週累計発注締済量 "
    xSql = xSql & "    , W.前週累計発注締済金額 "
    xSql = xSql & "    , W.食材表示色指定 "                         '50
    xSql = xSql & "    , W.発注量制限数 "
    xSql = xSql & "    , W.小数発注 "
    xSql = xSql & "    , W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "                            '55
    xSql = xSql & "    , W.摘要区分 "
    xSql = xSql & "    , W.業者食材CD "
    xSql = xSql & "    , W.検索時発注量0 "
    xSql = xSql & "    , W.検索時発注量1 "
    xSql = xSql & "    , W.検索時発注量2 "                          '60
    xSql = xSql & "    , W.検索時発注量3 "
    xSql = xSql & "    , W.検索時発注量4 "
    xSql = xSql & "    , W.検索時発注量5 "
    xSql = xSql & "    , W.検索時発注量6 "
    xSql = xSql & "    , W.開始日 "                                 '65
    xSql = xSql & "    , W.週間発注量制限数 "
    xSql = xSql & "    , W.他配送_当週累計発注量 "
    
    xSql_From = ""
    xSql_From = xSql_From & "FROM WH_週間発注入力2014 AS W  "
    xSql_From = xSql_From & "WHERE "
    xSql_From = xSql_From & "    W.作成日時 = ? "
    xSql_From = xSql_From & "    AND W.AspitID = ? "
    xSql_From = xSql_From & "    AND W.企業CD = ? "
    xSql_From = xSql_From & "    AND W.店舗CD = ? "
    xSql_From = xSql_From & "    AND W.部門CD = ? "
    Select Case CLng(Request("intShoriMode"))
    Case P_CON_SHORI_MODE_SEARCH_ENTERD,P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD
        xSql_From = xSql_From & "    AND W.検索時発注量0 + W.検索時発注量1 + W.検索時発注量2 + W.検索時発注量3 + W.検索時発注量4 + W.検索時発注量5 + W.検索時発注量6 "
        xSql_From = xSql_From & "     + W.発注締済量0 + W.発注締済量1 + W.発注締済量2 + W.発注締済量3 + W.発注締済量4 + W.発注締済量5 + W.発注締済量6 > 0 "
        Call csMonitorLog("meisai_ajax.asp", "afGetWorkData2")
    End Select
    xSql = xSql & xSql_From
    
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    " & cfRequestToCStrWithBASP("strHyojijunSql", objBASP)
    '※1週間の中で単価や仕入先が変わる場合は旧⇒新の順に表示されるようにする
    xSql = xSql & "   ,W.開始日"
    
    Call xParameterList.AddVarchar(apstrCreateDateTime, 19)     '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0) '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0) '部門CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetWorkData1", xSql, xParameterList)
    apintMeisai_SqlResult = cfSelectPageData_CPT(xSql, xParameterList, xPageHoukou, xMaxCount, aplngRcdNumber, apintRcdCount, aparrMeisaiData, "afGetWorkData(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    Select Case apintMeisai_SqlResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
        apProcessingResult = P_CON_AJAX_RESULT_SEARCH_NODATA
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_DEL
        apProcessingResult = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(apintMeisai_SqlResult), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    
    '未更新データの存在有無を取得
    Call csMonitorLog("meisai_ajax.asp", "afGetWorkData3")
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      'X' "
    xSql = xSql & xSql_From
    xSql = xSql & "    AND W.更新ﾌﾗｸﾞ = 1 "
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetWorkData2", xSql, xParameterList)
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afGetWorkData(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
    
    '合計金額を取得
    Call csMonitorLog("meisai_ajax.asp", "afGetWorkData4")
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      SUM(当週累計発注金額)                             AS 合計金額表示内容_未締 "
    xSql = xSql & "    , SUM(当週累計発注締済金額)                         AS 合計金額表示内容_発注締済 "
    xSql = xSql & "    , SUM(当週累計発注金額) + SUM(当週累計発注締済金額) AS 合計金額表示内容_合算金額 "
    xSql = xSql & xSql_From
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetWorkData3", xSql, xParameterList)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTable, "afGetWorkData(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'SQL_SUCCESS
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

'************************************************************************
'*  関数名      : afGetWeekDayColorDivision
'*  機能概要    : 曜日色区分を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetWeekDayColorDivision()
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afGetWeekDayColorDivision = False
    Call csMonitorLog("meisai_ajax.asp", "afGetWeekDayColorDivision")
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      CASE (  "
    xSql = xSql & "            SELECT "
    xSql = xSql & "                  COUNT(M_祝祭日.年月日)  "
    xSql = xSql & "            FROM M_祝祭日  "
    xSql = xSql & "            WHERE "
    xSql = xSql & "                M_祝祭日.年月日 = Z_年月日.年月日 "
    xSql = xSql & "           )  "
    xSql = xSql & "        WHEN 1 THEN 2  "
    xSql = xSql & "        ELSE CASE LEFT (DATENAME(WEEKDAY, Z_年月日.年月日), 1) "
    xSql = xSql & "                 WHEN '土' THEN 1  "
    xSql = xSql & "                 WHEN '日' THEN 2  "
    xSql = xSql & "                 ELSE 0  "
    xSql = xSql & "             END  "
    xSql = xSql & "      END 曜日背景色区分  "
    xSql = xSql & "FROM Z_年月日  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    Z_年月日.年月日 BETWEEN ? AND ? "
    
    Call xParameterList.AddVarchar(Request("strKitembi"), 10)
    Call xParameterList.AddVarchar(Format(DateAdd("d",6,Request("strKitembi")),"yyyy/mm/dd"), 10)
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetWeekDayColorDivision", xSql, xParameterList)
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList,xTempCnt, apWeekDayColorDivisionTable, "afGetWeekDayColorDivision(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetWeekDayColorDivision = True
    Case SQL_DATA_NONE
        apProcessingResult = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    
End Function


'************************************************************************
'*  関数名      : afPageMove
'*  機能概要    : ページ遷移処理
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : ページ遷移時、更新押下時に使用
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'************************************************************************
Function afPageMove
    afPageMove = False
    Call csMonitorLog("meisai_ajax.asp", "afPageMove")
    
    '検索時の作成日時を引き継いでセット
    apstrCreateDateTime = Request("strCreateDateTime")
    
    '明細部の表示前処理
    If Not afPrepareDisplayMeisai() Then
        Exit Function
    End If
    
    '明細表示項目取得
    If Not afGetMeisaiHyojiKomoku() Then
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
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.2.24  締時間設定無しチェックを廃止 by 鈴木
'************************************************************************
Function afUpdate()
    Dim xReturnValue
    Dim xUpdateTargetData()
    Dim xIdx
    Dim xUpdateDateTime
    Dim xHatchubi
    
    afUpdate = False
    
    'アクションログ出力(更新開始)
    Call asPutUserActionLog_Update_Start()
    Call csMonitorLog("meisai_ajax.asp", "afUpdate")
    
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
    If Not afGetUpdateTargetData(xReturnValue _
                                ,xUpdateTargetData _
                                ,Request("strCreateDateTime") _
                                ,Request("intTenpoCD") _
                                ,Request("intBumonCD")) Then
        Exit Function
    Else
        If xReturnValue = SQL_DATA_NONE Then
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
    
    '更新日付をセットする
    xUpdateDateTime = cfSetDatetime()
    
    apUpdateResultCount = 0 '更新結果件数
    
    For xIdx = 0 To Ubound(xUpdateTargetData,2)
        xShimeJikan  = ""   '初期化
        xCheckOKFlag = True '初期化
        
        'アクションログ出力(更新処理対象)
        Call asPutUserActionLog_Update_Target(xUpdateTargetData(1,xIdx),xUpdateTargetData(2,xIdx),xUpdateTargetData(4,xIdx))
        
        '発注締時間を取得する
        If CLng(xUpdateTargetData(1,xIdx)) <> 0 And CLng(xUpdateTargetData(2,xIdx)) = 0 Then
            '仕入先配送パターンの場合(仕入先CD <> 0 AND 配送部門CD = 0)
            xShimeJikan = apObjVbs_Order.cfGetShiireShimeTime(Session("Wk_ComCd") _
                                                             ,Request("intTenpoCD") _
                                                             ,xUpdateTargetData(1,xIdx) _
                                                             ,xUpdateTargetData(3,xIdx) _
                                                             ,xUpdateTargetData(4,xIdx) _
                                                             ,xHatchubi _
                                                             ,xRinjiSetteiKubun)
        Else
            '配送部門の場合
            xShimeJikan = apObjVbs_Order.cfGetHaisoShimeTime(Session("Wk_ComCd") _
                                              ,Request("intTenpoCD") _
                                              ,xUpdateTargetData(2,xIdx) _
                                              ,xUpdateTargetData(4,xIdx) _
                                              ,xHatchubi _
                                              ,xRinjiSetteiKubun)
        End If
        
        '発注締時間の取得結果に応じて処理を分岐
        Select Case xShimeJikan
            Case SQL_NG
                '締時間取得ＮＧ ⇒ 処理終了
                apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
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
        
        
        '締済みチェックを行う
        If xCheckOKFlag Then
            Select Case apObjVbs_Order.cfCheckShimeZumi(Request("strCreateDateTime") _
                                                       ,Request("intTenpoCD") _
                                                       ,Request("intBumonCD") _
                                                       ,0 _
                                                       ,xUpdateTargetData(1,xIdx) _
                                                       ,xUpdateTargetData(2,xIdx) _
                                                       ,xUpdateTargetData(4,xIdx) _
                                                       ,xUpdateTargetData(5,xIdx) _
                                                       ,xUpdateDateTime)
            Case SQL_NG
                apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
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
                                                               ,0 _
                                                               ,xUpdateTargetData(1,xIdx) _
                                                               ,xUpdateTargetData(2,xIdx) _
                                                               ,xUpdateTargetData(4,xIdx) _
                                                               ,xUpdateTargetData(5,xIdx) _
                                                               ,True)
            Case SQL_NG
                apProcessingResult = cfIIf(apObjVbs_Order.IsSystemRetryPossible, G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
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
        
        If xCheckOKFlag Then
            'チェックOKの場合、H_発注Fへの登録更新処理を行う。 
            xTempUpdateCount = apObjVbs_Order.cfUpdateWeeklyHacchuF(apShimeJikiKubun _
                                                                   ,Request("strCreateDateTime") _
                                                                   ,Request("intTenpoCD") _
                                                                   ,Request("intBumonCD") _
                                                                   ,xUpdateTargetData(1,xIdx) _
                                                                   ,xUpdateTargetData(2,xIdx) _
                                                                   ,xUpdateTargetData(4,xIdx) _
                                                                   ,xUpdateTargetData(5,xIdx) _
                                                                   ,apObjVbs_Order.cfGetHatchuSoteibi() _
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
                apUpdateResultCount = apUpdateResultCount + xTempUpdateCount
            End Select
        End If
    Next
    
    'アクションログ出力(更新終了)
    Call asPutUserActionLog_Update_End(apUpdateResultCount)
    
    '更新結果HTMLを生成
    Call asCreateHtml_UpdateResult()
    
    afUpdate = True
End Function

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
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.12  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
Function afGetUpdateTargetData(ByRef rReturnValue _
                              ,ByRef rUpdateTargetData() _
                              ,ByVal vCreateDateTime _
                              ,ByVal vTenpoCD _
                              ,ByVal vBumonCD)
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
    xSql = xSql & "    , W.基点日 "
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "FROM WH_週間発注入力2014 AS W  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    W.作成日時 = ? "
    xSql = xSql & "    AND W.AspitID = ? "
    xSql = xSql & "    AND W.企業CD = ? "
    xSql = xSql & "    AND W.店舗CD = ? "
    xSql = xSql & "    AND W.部門CD = ? "
    xSql = xSql & "    AND ((W.更新ﾌﾗｸﾞ = 1) OR (W.摘要更新ﾌﾗｸﾞ = 1 AND (W.発注量0 + W.発注量1 + W.発注量2 + W.発注量3 + W.発注量4 + W.発注量5 + W.発注量6) > 0)) "
    xSql = xSql & "GROUP BY "
    xSql = xSql & "    W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.営業所CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "    , W.基点日 "
    xSql = xSql & "    , W.仕入先名 "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝ名称 "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    W.仕入先CD "
    xSql = xSql & "    , W.配送部門CD "
    xSql = xSql & "    , W.配送ﾊﾟﾀｰﾝCD "
    
    Call xParameterList.AddVarchar(vCreateDateTime, 19)         '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(vTenpoCD, 4, 0)              '店舗CD
    Call xParameterList.AddNumeric(vBumonCD, 4, 0)              '部門CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetUpdateTargetData", xSql, xParameterList)
    rReturnValue = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, rUpdateTargetData, "afGetUpdateTargetData(meisai_ajax.asp)",Request("strLogName"),apblnConst_DebugMode)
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
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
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
'*  機能概要    : WH_週間発注入力2014を更新する
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.8.12  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
Function afUpdateWH_HatchuNyuryokuKoshin2014()
    Dim xSql
    Dim xTempCnt
    Dim xIdx
    Dim xIdx_ShokuzaiCD
    Dim xIdx_Hatchuryo
    Dim xResultCode
    
    'パラメータクエリ用
    Dim xParameterList
    Set xParameterList = New ParameterList
    
    Dim xNohimbi              '納品日配列
    Dim xShokuzaiCD           '食材CD配列
    Dim xGyoshaShokuzaiCD        '業者食材CD
    Dim xShiiresakiCD         '仕入先CD配列
    Dim xHaisoBumonCD         '配送部門CD配列
    Dim xHaisoPatternCD       '配送パターンCD配列
    Dim xHatchuryo            '発注量配列
    Dim xKaishibi             '開始日配列
    
    Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-1")
    
    xNohimbi                 = CStr(Request("strNohimbiCsv"))
    xShokuzaiCD              = CStr(Request("strShokuzaiCDCsv"))
    xGyoshaShokuzaiCD        = CStr(Request("strGyoshaShokuzaiCDCsv"))
    xShiiresakiCD            = CStr(Request("lngShiiresakiCDCsv"))
    xHaisoBumonCD            = CStr(Request("lngHaisoBumonCDCsv"))
    xHaisoPatternCD          = CStr(Request("intHaisoPatternCDCsv"))
    xHatchuryo               = CStr(Request("lngHatchuryoCsv"))
    xKaishibi                = CStr(Request("strKaishibiCsv"))
    
    xParameterList.Clear()
    xSql = ""
    xSql = xSql & "UPDATE [WH_週間発注入力2014] SET  "
    xSql = xSql & "    更新ﾌﾗｸﾞ = CASE WHEN 検索時発注量" & xNohimbi & " = ? THEN 更新ﾌﾗｸﾞ ELSE 1 END"
    xSql = xSql & "   ,発注量" & xNohimbi & " = ? "
    If xHatchuryo = "" Then
        Call xParameterList.AddMoney(0)                                 '発注量
        Call xParameterList.AddMoney(0)                                 '発注量
        Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-2")
    Else
        Call xParameterList.AddMoney(xHatchuryo)     '発注量
        Call xParameterList.AddMoney(xHatchuryo)     '発注量
        Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-3")
    End If
    
    xSql = xSql & "WHERE "
    xSql = xSql & "    [作成日時] = ? "
    xSql = xSql & "    AND [AspitID] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [部門CD] = ? "
    xSql = xSql & "    AND [基点日] = ? "
    xSql = xSql & "    AND [指定科目CD] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [業者食材CD] = ? "
    xSql = xSql & "    AND [仕入先CD] = ? "
    xSql = xSql & "    AND [配送部門CD] = ? "
    xSql = xSql & "    AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "    AND [開始日] = ? "
    
    Call xParameterList.AddVarchar(Request("strCreateDateTime"), 19)    '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(Request("strKitembi"), 10)           '基点日
    Call xParameterList.AddNumeric(Request("intShiteiKamokuCD"), 4, 0)  '指定科目CD
    Call xParameterList.AddVarchar(xShokuzaiCD, 13)                     '食材CD
    Call xParameterList.AddVarchar(xGyoshaShokuzaiCD, 13)               '業者食材CD
    Call xParameterList.AddNumeric(xShiiresakiCD, 8, 0)                 '仕入先CD
    Call xParameterList.AddNumeric(xHaisoBumonCD, 8, 0)                 '配送部門CD
    Call xParameterList.AddNumeric(xHaisoPatternCD, 4, 0)               '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddVarchar(xKaishibi, 10)                       '開始日
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-1", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-4")
    xSql = ""
    xSql = xSql & "UPDATE [WH_週間発注入力2014] SET "
    xSql = xSql & "    当週累計発注量 = TEMP_週間発注入力2014.当週累計発注量 "
    xSql = xSql & "    , 当週累計発注金額 = TEMP_週間発注入力2014.当週累計発注金額  "
    '配送ﾊﾟﾀｰﾝや仕入先を絞り込んで検索した時に検索時の[他配送_当週累計発注量]がクリアされてしまわないようにする
    xSql = xSql & "    , 他配送_当週累計発注量  = CASE WHEN TEMP_全配送ﾊﾟﾀｰﾝ発注量.件数 = 1 "
    xSql = xSql & "                                    THEN 他配送_当週累計発注量 "
    xSql = xSql & "                                    ELSE TEMP_全配送ﾊﾟﾀｰﾝ発注量.当週累計全発注量  - (TEMP_週間発注入力2014.当週累計発注量 + TEMP_週間発注入力2014.当週累計発注締済量) "
    xSql = xSql & "                                    END "
    xSql = xSql & "FROM "
    xSql = xSql & "    (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              作成日時 "
    xSql = xSql & "            , AspitID "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 食材CD "
    xSql = xSql & "            , 仕入先CD "
    xSql = xSql & "            , 配送部門CD "
    xSql = xSql & "            , 配送ﾊﾟﾀｰﾝCD "
    xSql = xSql & "            , 開始日 "
    xSql = xSql & "            , (発注量0 + 発注量1 + 発注量2 + 発注量3 + 発注量4 + 発注量5 + 発注量6) AS 当週累計発注量 "
    xSql = xSql & "            , ROUND((発注量0 + 発注量1 + 発注量2 + 発注量3 + 発注量4 + 発注量5 + 発注量6) * 入数 * 単価,2,0) AS 当週累計発注金額  "
    xSql = xSql & "            , 当週累計発注締済量 "
    xSql = xSql & "        FROM WH_週間発注入力2014 "
    xSql = xSql & "    ) AS TEMP_週間発注入力2014  "
    '【全配送ﾊﾟﾀｰﾝ発注量】
    xSql = xSql & "    INNER JOIN (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              作成日時 "
    xSql = xSql & "            , AspitID "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 食材CD "
    xSql = xSql & "            , 配送部門CD "
    xSql = xSql & "            , COUNT(食材CD) AS 件数 "
    xSql = xSql & "            , SUM(発注量0 + 発注量1 + 発注量2 + 発注量3 + 発注量4 + 発注量5 + 発注量6 + 当週累計発注締済量 ) AS 当週累計全発注量 "
    xSql = xSql & "        FROM WH_週間発注入力2014 "
    xSql = xSql & "        GROUP BY "
    xSql = xSql & "              作成日時 "
    xSql = xSql & "            , AspitID "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 店舗CD "
    xSql = xSql & "            , 部門CD "
    xSql = xSql & "            , 食材CD "
    xSql = xSql & "            , 配送部門CD "
    xSql = xSql & "    ) AS TEMP_全配送ﾊﾟﾀｰﾝ発注量  "
    xSql = xSql & "    ON TEMP_全配送ﾊﾟﾀｰﾝ発注量.作成日時 = TEMP_週間発注入力2014.作成日時  "
    xSql = xSql & "    AND TEMP_全配送ﾊﾟﾀｰﾝ発注量.AspitID = TEMP_週間発注入力2014.AspitID  "
    xSql = xSql & "    AND TEMP_全配送ﾊﾟﾀｰﾝ発注量.企業CD = TEMP_週間発注入力2014.企業CD  "
    xSql = xSql & "    AND TEMP_全配送ﾊﾟﾀｰﾝ発注量.店舗CD = TEMP_週間発注入力2014.店舗CD  "
    xSql = xSql & "    AND TEMP_全配送ﾊﾟﾀｰﾝ発注量.部門CD = TEMP_週間発注入力2014.部門CD  "
    xSql = xSql & "    AND TEMP_全配送ﾊﾟﾀｰﾝ発注量.食材CD = TEMP_週間発注入力2014.食材CD  "
    xSql = xSql & "    AND TEMP_全配送ﾊﾟﾀｰﾝ発注量.配送部門CD = TEMP_週間発注入力2014.配送部門CD  "
    
    xSql = xSql & "WHERE "
    xSql = xSql & "    WH_週間発注入力2014.作成日時 = TEMP_週間発注入力2014.作成日時  "
    xSql = xSql & "    AND WH_週間発注入力2014.AspitID = TEMP_週間発注入力2014.AspitID  "
    xSql = xSql & "    AND WH_週間発注入力2014.企業CD = TEMP_週間発注入力2014.企業CD  "
    xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = TEMP_週間発注入力2014.店舗CD  "
    xSql = xSql & "    AND WH_週間発注入力2014.部門CD = TEMP_週間発注入力2014.部門CD  "
    xSql = xSql & "    AND WH_週間発注入力2014.食材CD = TEMP_週間発注入力2014.食材CD  "
    xSql = xSql & "    AND WH_週間発注入力2014.仕入先CD = TEMP_週間発注入力2014.仕入先CD  "
    xSql = xSql & "    AND WH_週間発注入力2014.配送部門CD = TEMP_週間発注入力2014.配送部門CD  "
    xSql = xSql & "    AND WH_週間発注入力2014.配送ﾊﾟﾀｰﾝCD = TEMP_週間発注入力2014.配送ﾊﾟﾀｰﾝCD  "
    xSql = xSql & "    AND WH_週間発注入力2014.開始日 = TEMP_週間発注入力2014.開始日 "
    xSql = xSql & "    AND WH_週間発注入力2014.作成日時 = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.AspitID = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.企業CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.店舗CD = ? "
    xSql = xSql & "    AND WH_週間発注入力2014.部門CD = ? "
    
    Call xParameterList.AddVarchar(Request("strCreateDateTime"), 19)    '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-2", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    '発注量を元に戻したものの更新ﾌﾗｸﾞを下ろす
    xParameterList.Clear()
    Call csMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-5")
    xSql = ""
    xSql = xSql & "UPDATE [WH_週間発注入力2014] SET  "
    xSql = xSql & "    更新ﾌﾗｸﾞ = 0 "
    xSql = xSql & "WHERE "
    xSql = xSql & "    [作成日時] = ? "
    xSql = xSql & "    AND [AspitID] = ? "
    xSql = xSql & "    AND [企業CD] = ? "
    xSql = xSql & "    AND [店舗CD] = ? "
    xSql = xSql & "    AND [部門CD] = ? "
    xSql = xSql & "    AND [基点日] = ? "
    xSql = xSql & "    AND [指定科目CD] = ? "
    xSql = xSql & "    AND [食材CD] = ? "
    xSql = xSql & "    AND [業者食材CD] = ? "
    xSql = xSql & "    AND [仕入先CD] = ? "
    xSql = xSql & "    AND [配送部門CD] = ? "
    xSql = xSql & "    AND [配送ﾊﾟﾀｰﾝCD] = ? "
    xSql = xSql & "    AND [開始日] = ? "
    xSql = xSql & "    AND 発注量0 = 検索時発注量0 "
    xSql = xSql & "    AND 発注量1 = 検索時発注量1 "
    xSql = xSql & "    AND 発注量2 = 検索時発注量2 "
    xSql = xSql & "    AND 発注量3 = 検索時発注量3 "
    xSql = xSql & "    AND 発注量4 = 検索時発注量4 "
    xSql = xSql & "    AND 発注量5 = 検索時発注量5 "
    xSql = xSql & "    AND 発注量6 = 検索時発注量6 "
    
    Call xParameterList.AddVarchar(Request("strCreateDateTime"), 19)    '作成日時
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)              'AspitID
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)           '企業CD
    Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)         '店舗CD
    Call xParameterList.AddNumeric(Request("intBumonCD"), 4, 0)         '部門CD
    Call xParameterList.AddVarchar(Request("strKitembi"), 10)           '基点日
    Call xParameterList.AddNumeric(Request("intShiteiKamokuCD"), 4, 0)  '指定科目CD
    Call xParameterList.AddVarchar(xShokuzaiCD, 13)                     '食材CD
    Call xParameterList.AddVarchar(xGyoshaShokuzaiCD, 13)               '業者食材CD
    Call xParameterList.AddNumeric(xShiiresakiCD, 8, 0)                 '仕入先CD
    Call xParameterList.AddNumeric(xHaisoBumonCD, 8, 0)                 '配送部門CD
    Call xParameterList.AddNumeric(xHaisoPatternCD, 4, 0)               '配送ﾊﾟﾀｰﾝCD
    Call xParameterList.AddVarchar(xKaishibi, 10)                       '開始日
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afUpdateWH_HatchuNyuryokuKoshin2014-3", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afUpdateWH_HatchuNyuryokuKoshin2014(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End If
    
    apProcessingResult = P_CON_AJAX_RESULT_SUCCESS
    
    Set xParameterList = Nothing
    afUpdateWH_HatchuNyuryokuKoshin2014 = True
    
End Function


'************************************************************************
'*  関数名      : afDeleteFromOrderBook
'*  機能概要    : 店舗オーダーブックから削除
'*  引数        : 無し
'*  戻り値      : True ：正常
'*              : False：異常
'*  備考        : OB設定の削除ボタン押下時の処理
'*              : 業態オーダーブックは当画面では削除不可
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afDeleteFromOrderBook()
    Dim xSql
    Dim xTempCnt
    Dim xResultCode
    
    'アクションログ出力
    Call asPutUserActionLog_Delete_OrderBook_Start(Request("strShokuzaiCD"),Request("intHatchuBunruiCD"))
    Call csMonitorLog("meisai_ajax.asp", "afDeleteFromOrderBook")
    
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
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afDeleteFromOrderBook", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afDeleteFromOrderBook(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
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
'*  関数名      : afGetMNT_TokubetsuLabelChikan
'*  機能概要    : MNT_特別ラベル置換を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14. 2.21 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Function afGetMNT_TokubetsuLabelChikan()
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xResultCode
    
    afGetMNT_TokubetsuLabelChikan = False
    Call csMonitorLog("meisai_ajax.asp", "afGetMNT_TokubetsuLabelChikan")
    Set xParameterList = New ParameterList
    
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      置換ﾗﾍﾞﾙ  "
    xSql = xSql & "FROM MNT_特別ﾗﾍﾞﾙ置換  "
    xSql = xSql & "WHERE "
    xSql = xSql & "    企業区分 = 3  "
    xSql = xSql & "    AND 企業CD = ? "
    xSql = xSql & "    AND 元ﾗﾍﾞﾙ = '納品日' "
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)          '企業CD
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afGetMNT_TokubetsuLabelChikan", xSql, xParameterList)
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList,apNohimbiTokubetsuLabelChikan, "afGetMNT_TokubetsuLabelChikan(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetMNT_TokubetsuLabelChikan = True
    Case SQL_DATA_NONE
        apNohimbiTokubetsuLabelChikan = "納品日"
        afGetMNT_TokubetsuLabelChikan = True
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select
    
    Set xParameterList = Nothing
    
End Function





'*******************************************************************************
'*----- 変換系の関数
'*******************************************************************************

'************************************************************************
'*  関数名      : afConversionHeaderDate
'*  機能概要    : ヘッダー部の日付に変換
'*  引数        : 無し
'*  戻り値      : MM/DD<br>(曜日)
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'************************************************************************
Function afConversionHeaderDate(vAddDate)
    afConversionHeaderDate = Format(DateAdd("d",vAddDate,Request("strKitembi")),"mm/dd") & "<br>(" & WeekdayName(Weekday(DateAdd("d",vAddDate,Request("strKitembi"))),True) & ")"
End Function

'************************************************************************
'*  関数名      : IsKakuteiNyuryoku
'*  機能概要    : 確定入力判断
'*  引数        : vYobiKubun：曜日区分
'*  戻り値      : True：確定入力、False：確定入力でない
'*  備考        : 発注想定日の曜日区分と一致している場合、確定入力
'*  更新履歴    : Rev 14. 2.10 新規作成 by 田坂
'************************************************************************
Function IsKakuteiNyuryoku(vYobiKubun)
    If CLng(vYobiKubun) = Weekday(Request("strHatchuSoteibi")) Then
        IsKakuteiNyuryoku = True
    Else
        IsKakuteiNyuryoku = False
    End If
End Function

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
'*  関数名      : afDispHatchuryo
'*  機能概要    : 表示用発注量を生成
'*  引数        : vMark        ：""：更新されていない、"*"：更新されている
'*              : vHatchuryo   ：発注量
'*              : vShimeZumiRyo：発注締済量
'*  戻り値      : 表示用発注量
'*  備考        : 
'*  更新履歴    : Rev 14. 2. 6 新規作成 by 田坂
'************************************************************************
Function afDispHatchuryo(ByVal vMark,ByVal vHatchuryo,ByVal vShimeZumiRyo)
    Dim xTempHatchuryo
    
    xTempHatchuryo = vHatchuryo
    
    If CLng(apShimeJikiKubun) = 0 Then
        '発注データをプールする場合(1段表示)、発注量 + 発注締済量
        xTempHatchuryo = xTempHatchuryo + vShimeZumiRyo
    End If
    
    If vMark = "" And xTempHatchuryo = 0 Then
        '更新されていないかつ発注量0の場合はブランク
        xTempHatchuryo = ""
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





'*******************************************************************************
'*----- ＨＴＭＬ作成処理系の関数
'*******************************************************************************

'************************************************************************
'*  関数名      : asCreateHtml_Meisai_Search()
'*  機能概要    : 検索処理結果HTMLを作成
'*  引数        : 無し
'*  備考        : ※Rev 16.2.8 IE9のレイアウト異常はdefault_html.aspで対応するので、こちらの対応分を戻しました。
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 14.12.24 IE8で100件表示後のページ遷移がエラーとなる現象を回避 by 森川
'*              : Rev 16.2.8   発注データをプールする場合に当週累計発注量に締済の発注量が加味されない不具合対応 by 森川
'*              : Rev 16.3.14  ウインドウサイズが小さい時に明細の先頭のテキストボックスの上部が隠れる不具合対応 by 森川
'*              : Rev 16.6.7   PC以外の場合、入力チェックエラー時に、前の値に戻すように修正 by 吉村
'*              : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.25 数値入力用InputNumber導入（タブレット・スマートフォン） by 吉村
'*              : Rev 19.8.28  【保守対応】 明細部のレイアウト不具合対応(help-4258) by 末永
'*              : Rev 19.11.7  No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'************************************************************************
Sub asCreateHtml_Meisai_Search()
    'MNT_発注表示項目.項目IDの値
    Const CON_OBSETTEI              = 51    'OB設定
    Const CON_TEKIYO                = 52    '摘要
    Const CON_SHOKUZAICD            = 53    '食材コード
    Const CON_SHOKUZAIMEI           = 54    '食材名【規格】
    Const CON_SHIIRESAKICD          = 55    '仕入先コード
    Const CON_SHIIRESAKIMEI         = 56    '仕入先名
    Const CON_HAISOPATTERNCD        = 57    '配送パターンコード
    Const CON_HAISOPATTERN          = 58    '配送パターン
    Const CON_IRISU                 = 59    '入数
    Const CON_KITEMBIZENJITSU       = 60    '基点日前日
    Const CON_KITEMBIFUKUMU1SHUKAN  = 61    '基点日含む1週間
    Const CON_HATCHUTANICD          = 62    '発注単位CD
    Const CON_HATCHUTANI            = 63    '発注単位
    Const CON_HATCHUTANKA           = 64    '発注単価
    Const CON_TANKATANICD           = 65    '単価単位CD
    Const CON_TANKATANI             = 66    '単価単位
    Const CON_TANKA                 = 67    '単価
    Const CON_TOSHURUIKEISURYO      = 68    '当週累計数量
    Const CON_TOSHURUIKEIKINGAKU    = 69    '当週累計金額
    Const CON_ZENSHURUIKEISURYO     = 70    '前週累計数量
    Const CON_ZENSHURUIKEIKINGAKU   = 71    '前週累計金額
    Const CON_DAIBUNRUICD           = 72    '大分類CD
    Const CON_DAIBUNRUIMEI          = 73    '大分類名
    Const CON_CHUBUNRUICD           = 74    '中分類CD
    Const CON_CHUBUNRUIMEI          = 75    '中分類名
    
    'インデックス
    Dim xIdx_X  '横軸
    Dim xIdx_Y  '縦軸
    Dim xIdx_X_Bumon
    
    '【累計期間用】
    Dim xThisWeekFrom                   '当週累計From
    Dim xThisWeekTo                     '当週累計To
    Dim xLastWeekFrom                   '前週累計From
    Dim xLastWeekTo                     '前週累計To
    
    '【明細用変数】
    Dim xClassMeisaiHeader              'クラス(ヘッダー)(td)
    Dim xClassMeisaiHeaderWeekDayColor  'クラス(ヘッダー)(td)(曜日背景色用)
    Dim xClassMeisaiHeader_span         'クラス(ヘッダー)(span)
    Dim xIdkMeisaiHeader_span           'クラス(ヘッダー)(id)
    Dim xClassMeisai                    'クラス(明細)
    Dim xControl                        'コントロール
    Dim xClassRowColor                  '明細1行の色
    Dim xStyleRowColor                  '明細1行の色(IE8で背景色が出ない対策)
    Dim xBeforeShokuzaiCD               '1つ前の食材CD
    Dim xShokuzaiBackColor              '食材の背景色
    
    '【▼ボタン用】
    Dim xDisplayDetailAreaFlag          'True：▼ボタン押下時に表示する、False：ヘッダ部に表示する
    Dim xDetailAreaHeader               '▼ボタン押下時に表示する項目の項目名
    Dim xDetailAreaValue                '▼ボタン押下時に表示する項目の値
    Dim xDetailAreaHtml                 '▼ボタン押下時に表示するHTML
    
    '【表示＆hiddenで使う項目】
    Dim xNohimbi                        '納品日
    Dim xShokuzaiCD                     '食材CD
    Dim xShiiresakiCD                   '仕入先CD
    Dim xHaisoBumonCD                   '配送部門CD
    Dim xHaisoPatternCD                 '配送パターンCD
    Dim xHatchuTanka                    '発注単価
    Dim xKingaku                        '金額
    
    Dim xClassHeaderDatePart            '日付表示部用クラス(タブレット・スマホ用)
    Dim xClassDisp                      '日毎項目表示用クラス(スマホ用)
    Dim xTempTdClass                    '発注量用クラス(タブレット用)
    Dim xGray                           '発注量用Gray(スマホ用)
    Dim xDisabled                       '発注量用disabled(スマホ用)
    
    '累計期間をセット
    xThisWeekFrom = Format(Request("strKitembi"),"mm/dd")                   '当週累計From
    xThisWeekTo   = Format(DateAdd("d",6,Request("strKitembi")),"mm/dd")    '当週累計To
    xLastWeekFrom = Format(DateAdd("d",-7,Request("strKitembi")),"mm/dd")   '前週累計From
    xLastWeekTo   = Format(DateAdd("d",-1,Request("strKitembi")),"mm/dd")   '前週累計To
    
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
<%If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
    <table style="width:98%;">
        <tr>
            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                <td class="TotalPeriod" nowrap>
                    【累計期間】 当週累計：<%=xThisWeekFrom%> ～ <%=xThisWeekTo%>　　　前週累計：<%=xLastWeekFrom%> ～ <%=xLastWeekTo%>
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
<%End If%>
<%
'--------------------------------------------------
' ページ遷移部
'--------------------------------------------------
    Dim xMaxCount           'データ表示件数
    Dim xRcdNumber          'データレコード位置
    Dim xSearchResult       'データ検索結果
    Dim xPage               '現在ページ
    Dim xPageMax            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    Dim xRowSpan
    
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
    <div>
        <table>
            <tr>
                <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                    <td width="45px" nowrap>
                        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
                         onclick="asPageMove_Meisai(this);" />
                    </td>
                    <td width="45px" nowrap>
                        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
                         onclick="asPageMove_Meisai(this);" />
                    </td>
                    <td width="140px" class="cell_right" nowrap>
                        <select id="selMeisai_Page" class="selNum4" style="vertical-align:middle;">
                        <%  For xIdx = 1 To xPageMax %>
                            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
                        <%  Next %>
                        </select>
                        /<% = xPageMax %>ページ
                    </td>
                    <td width="60px" class="cell_left" nowrap>
                        （<%=apintRcdCount%>件）
                    </td>
                    <td width="45px" nowrap>
                        <%If xVisibleBtnNext = "visible" Then%>
                            <a href="#" id="imgMeisai_PageNext" onclick="asPageMove_Meisai(this);"><img id="idMeisai_PageNext" src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" /></a>
                        <%Else%>
                            <img id="idMeisai_PageNext" src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" />
                        <%End If%>
                    </td>
                    <td width="45px" nowrap>
                        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
                         onclick="asPageMove_Meisai(this);" />
                    </td>
                    <td width="250px" class="cell_right" nowrap>
                        表示件数
                        <select id="selMeisai_MaxCount" class="selNum3">
                        <% For xIdx = 0 To UBound(aparrMaxCount) %>
                            <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
                        <% Next %>
                        </select>
                        件
                    </td>
                    <input type="hidden" id="hidMeisai_Page"          value="<% = xPage %>" />
                    <input type="hidden" id="hidMeisai_MaxCount"      value="<% = xMaxCount %>" />
                    <input type="hidden" id="hidMeisai_RcdNumber"     value="<% = aplngRcdNumber %>" />
                    <input type="hidden" id="hidMeisai_PageMax"       value="<% = xPageMax %>" />
                <%End If%>
                <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                    <td nowrap>
                        <span class="BoldRed">　＊</span>マークは未更新を表しています。
                    </td>
                <%Else%>
                    <td nowrap>
                        　
                        <img src="<% = G_CON_IMG_ICON_KAKUTEI_NYURYOKU_NOHIMBI %>" alt='確定入力納品日' />
                    </td>
                    <td nowrap>
                        ：確定入力納品日
                    </td>
                    <td nowrap>
                        <span class="BoldRed">　＊</span>マークは未更新を表しています。
                    </td>
                    <%If CLng(apShimeJikiKubun) = 1 Then%>
                        <!--M_発注ｺﾝﾄﾛｰﾙ.発注入力ﾃﾞｰﾀの締時機 = 1(納品日に関係無く、締時間のタイミングで締める)の場合のみ表示-->
                        <td nowrap>
                            <span>　上段：発注量　下段：締済量</span>
                        </td>
                    <%End If%>
                <%End If%>
            </tr>
        </table>
    </div>
    <%If apObSettei_DisplayFlag And (apObSetteiKubun = P_CON_OBSETTEI_HIDE) Then%>
        <div>
            <span class="BoldRed">業態発注分類のオーダーブックからは削除できません。</span>
        </div>
    <%End If%>

<%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
</td>
<td id='idtdMeisaiTop2' style='background-color:White'></td>
</tr>
</table>
<%End If%>

    <input type="hidden" id='idSearchResultCount' value='<%=apintRcdCount%>'/>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
    <table id='idMeisaiHeader' class="tbl_radius tbl_shadow tbl_border" style="table-layout:fixed;filter:progid:DXImageTransform.Microsoft.Gradient(Enabled=1,GradientType=0,StartColorStr=#4169E1,EndColorStr=#0000FF);width:100px;">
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
                Case CON_OBSETTEI               'OB設定
                    If apObSettei_DisplayFlag And (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                        xClassMeisaiHeader = "OBSETTEI_Width"
                    End If
                Case CON_TEKIYO                 '摘要
                    If apTekiyo_DisplayFlag And (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                        'M_摘要管理が存在する場合のみ表示
                        xClassMeisaiHeader = "TEKIYO_Width"
                    End If
                Case CON_SHOKUZAICD             '食材コード
                    xClassMeisaiHeader = "SHOKUZAICD_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_SHOKUZAIMEI            '食材名
                    xClassMeisaiHeader = "SHOKUZAIMEI_Width"
                Case CON_HAISOPATTERNCD         '配送パターンCD
                    xClassMeisaiHeader = "HAISOPATTERNCD_Width"
                Case CON_HAISOPATTERN           '配送パターン名称
                    xClassMeisaiHeader = "HAISOPATTERN_Width"
                Case CON_IRISU                  '入数
                    xClassMeisaiHeader = "IRISU_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_KITEMBIZENJITSU        '基点日前日
                    xClassMeisaiHeader = "KITEMBIZENJITSU_Width past_BackgroundColor"
                Case CON_KITEMBIFUKUMU1SHUKAN   '基点日含む1週間
                    xClassMeisaiHeader = "KITEMBIFUKUMU1SHUKAN_Width"
                Case CON_TOSHURUIKEISURYO       '当週累計数量
                    xClassMeisaiHeader = "TOSHURUIKEISURYO_Width"
                Case CON_TOSHURUIKEIKINGAKU     '当週累計金額
                    xClassMeisaiHeader = "TOSHURUIKEIKINGAKU_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_ZENSHURUIKEISURYO      '前週累計数量
                    xClassMeisaiHeader = "ZENSHURUIKEISURYO_Width past_BackgroundColor"
                    xDisplayDetailAreaFlag = True
                Case CON_ZENSHURUIKEIKINGAKU    '前週累計金額
                    xClassMeisaiHeader = "ZENSHURUIKEIKINGAKU_Width past_BackgroundColor"
                    xDisplayDetailAreaFlag = True
                Case CON_HATCHUTANICD           '発注単位CD
                    xClassMeisaiHeader = "HATCHUTANICD_Width"
                Case CON_HATCHUTANI             '発注単位
                    xClassMeisaiHeader = "HATCHUTANI_Width"
                    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then
                        xDisplayDetailAreaFlag = True
                    End If
                Case CON_HATCHUTANKA            '発注単価
                    xClassMeisaiHeader = "HATCHUTANKA_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_TANKATANI              '単価単位
                    xClassMeisaiHeader = "TANKATANI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_TANKA                  '単価
                    xClassMeisaiHeader = "TANKA_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_SHIIRESAKICD           '仕入先CD
                    xClassMeisaiHeader = "SHIIRESAKICD_Width"
                Case CON_SHIIRESAKIMEI          '仕入先名
                    xClassMeisaiHeader = "SHIIRESAKIMEI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_DAIBUNRUICD            '大分類CD
                    xClassMeisaiHeader = "DAIBUNRUICD_Width"
                Case CON_DAIBUNRUIMEI           '大分類名
                    xClassMeisaiHeader = "DAIBUNRUIMEI_Width"
                    xDisplayDetailAreaFlag = True
                Case CON_CHUBUNRUICD            '中分類CD
                    xClassMeisaiHeader = "CHUBUNRUICD_Width"
                Case CON_CHUBUNRUIMEI           '中分類名
                    xClassMeisaiHeader = "CHUBUNRUIMEI_Width"
                    xDisplayDetailAreaFlag = True
                End Select%>
                
                <%If Len(xClassMeisaiHeader) Then%>
                    <%If xDisplayDetailAreaFlag And (Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                        '詳細エリアに表示する項目かつPC以外の場合
                        '詳細エリアに表示する項目を配列に保持
                        If IsArray(xDetailAreaHeader) Then
                            Redim Preserve xDetailAreaHeader(Ubound(xDetailAreaHeader)+1)
                        Else
                            Redim xDetailAreaHeader(0)
                        End If
                        xDetailAreaHeader(Ubound(xDetailAreaHeader)) = aparrHatchuHyojiKomoku(1,xIdx_X)
                    ElseIf cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                        'PCの場合
                        Select Case CLng(aparrHatchuHyojiKomoku(0,xIdx_X))
                        Case CON_KITEMBIZENJITSU%>
                            <th class="sub_cell_header cell_center <%=xClassMeisaiHeader%>">
                                <span><%=afConversionHeaderDate(-1) %></span>
                            </th>
                        <%Case CON_KITEMBIFUKUMU1SHUKAN
                            For xIdx = 0 To 6
                                Select Case apWeekDayColorDivisionTable(0,xIdx)
                                Case 0  '平日
                                    xClassMeisaiHeaderWeekDayColor = ""
                                Case 1  '土曜日
                                    xClassMeisaiHeaderWeekDayColor = " Saturday_BackgroundColor"
                                Case 2  '日祝日
                                    xClassMeisaiHeaderWeekDayColor = " Holiday_BackgroundColor"
                                End Select%>
                                <th class="sub_cell_header cell_center <%=xClassMeisaiHeader & xClassMeisaiHeaderWeekDayColor%>">
                                    <span><%=afConversionHeaderDate(xIdx) %></span>
                                </th>
                            <%Next
                        Case Else%>
                            <th class="sub_cell_header cell_center <%=xClassMeisaiHeader%>">
                                <span class='<%=xClassMeisaiHeader_span%>' id='<%=xIdkMeisaiHeader_span%>'><%=aparrHatchuHyojiKomoku(1,xIdx_X) %></span>
                            </th>
                        <%End Select%>
                    <%End If%>
                <%End If%>
            <% Next %>
        </tr>
        </thead>
    </table>
</div><!--固定エリア終了-->

<%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
    <table class="tbl_radius tbl_shadow tbl_border idMeisaiTable" style="table-layout:fixed; overflow: auto;width:100px;" id='idMeisaiTable'>
<%Else%>
    <table class="tbl_radius tbl_shadow tbl_border" style="table-layout:fixed;overflow: auto;width:100%;" id='idMeisaiTable'>
<%End If%>
<!--明細-->
        <tbody id='idMeisaitbody'>
        <%For xIdx_Y = 0 To UBound(aparrMeisaiData,2)%>
            <tr>
                <%For xIdx_X = 0 To Ubound(aparrHatchuHyojiKomoku,2)
                    xClassMeisai = ""
                    xControl = ""
                    xShokuzaiBackColor = ""
                    xDisplayDetailAreaFlag = False
                    xRowSpan = ""
                    
                    'DB登録用
                    xNohimbi        = aparrMeisaiData(2,XIdx_Y)     '納品日
                    xShokuzaiCD     = aparrMeisaiData(37,XIdx_Y)    '食材CD
                    xShiiresakiCD   = aparrMeisaiData(53,XIdx_Y)    '仕入先CD
                    xHaisoBumonCD   = aparrMeisaiData(54,XIdx_Y)    '配送部門CD
                    xHaisoPatternCD = aparrMeisaiData(55,XIdx_Y)    '配送パターンCD
                    
                    '合計金額計算用
                    xHatchuTanka    = aparrMeisaiData(31,XIdx_Y)    '発注単価
                    xKingaku        = aparrMeisaiData(27,XIdx_Y)    '金額
                    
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
                            If CLng(apShimeJikiKubun) = 1 Then
                                xRowSpan = "rowspan = 2"
                            End If
                        End If
                    Case CON_TEKIYO                             '摘要
                        If apTekiyo_DisplayFlag And (cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                            'M_摘要管理が存在する場合のみ表示
                            xClassMeisai = "TEKIYO_Meisai TEKIYO_Width"
                            xControl = aparrMeisaiData(0,XIdx_Y)
                        End If
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_SHOKUZAICD                         '食材CD
                        xClassMeisai = "SHOKUZAICD_Meisai SHOKUZAICD_Width"
                        xControl = xShokuzaiCD
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_SHOKUZAIMEI                        '食材名称
                        If ((apTekiyo_DisplayFlag And CLng(aparrMeisaiData(56,XIdx_Y)) <> 0) Or apShokuNoAnshin_DisplayFlag) And cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            '摘要or食の安心情報を表示の場合はリンク表示
                            xClassMeisai = "SHOKUZAIMEI_Meisai_link SHOKUZAIMEI_Width"
                        Else
                            '摘要and食の安心情報を非表示の場合はラベル表示
                            xClassMeisai = "SHOKUZAIMEI_Meisai SHOKUZAIMEI_Width"
                        End If
                        
                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            xClassMeisai = xClassMeisai & " clsShokuzaiMeisho clsShokuzaiLink"
                        End If
                        
                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            xControl = aparrMeisaiData(1,XIdx_Y)
                            If CLng(apShimeJikiKubun) = 1 Then
                                xRowSpan = "rowspan = 2"
                            End If
                        Else
                            'PC以外の場合は詳細表示ボタンを表示
                            xControl = "<table>"
                            xControl = xControl & "<tr>"
                            xControl = xControl & "<td>"
                            xControl = xControl & "<button class='disabledSwitchBtn');><font class='clsTriangle'>▼</font></button>"
                            xControl = xControl & "</td>"
                            xControl = xControl & "<td class='clsShokuzaiMeisho'>"
                            xControl = xControl & aparrMeisaiData(1,XIdx_Y)
                            xControl = xControl & "</td>"
                            xControl = xControl & "</tr>"
                            xControl = xControl & "</table>"
                            xControl = xControl & "<div class='clsDetail'></div>"
                        End If
                        
                        'オーダーブックで色指定されている場合、背景色を設定
                        If Len(aparrMeisaiData(50,XIdx_Y)) Then
                            xShokuzaiBackColor = "style='background:linear-gradient(to bottom, " & aparrMeisaiData(50,XIdx_Y) & ", " & aparrMeisaiData(50,XIdx_Y) & ");filter:"";' bgcolor=" & aparrMeisaiData(50,XIdx_Y)
                        End If
                    Case CON_HAISOPATTERNCD                     '配送パターンCD
                        xClassMeisai = "HAISOPATTERNCD_Meisai HAISOPATTERNCD_Width"
                    Case CON_HAISOPATTERN                       '配送パターン名称
                        xClassMeisai = "HAISOPATTERN_Meisai HAISOPATTERN_Width"
                        xControl = aparrMeisaiData(2,XIdx_Y)
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_IRISU                              '入数
                        xClassMeisai = "IRISU_Meisai IRISU_Width"
                        xControl = aparrMeisaiData(3,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_KITEMBIZENJITSU                    '基点日前日
                        xClassMeisai = "KITEMBIZENJITSU_Meisai KITEMBIZENJITSU_Width"
                        xControl = afDispHatchuryo("",aparrMeisaiData(18,XIdx_Y),aparrMeisaiData(38,XIdx_Y))
                    Case CON_KITEMBIFUKUMU1SHUKAN   '基点日含む1週間
                        xClassMeisai = "KITEMBIFUKUMU1SHUKAN_Meisai KITEMBIFUKUMU1SHUKAN_Width"
                    Case CON_TOSHURUIKEISURYO       '当週累計数量
                        xClassMeisai = "TOSHURUIKEISURYO_Meisai TOSHURUIKEISURYO_Width"
                        xControl = "<span id='idcalcToshuRuikeiSuryo_Y" & XIdx_Y & "' class=""calcToshuRuikeiSuryo"">" & aparrMeisaiData(26,XIdx_Y) & "</span>"
                    Case CON_TOSHURUIKEIKINGAKU     '当週累計金額
                        xClassMeisai = "TOSHURUIKEIKINGAKU_Meisai TOSHURUIKEIKINGAKU_Width"
                        xControl = "<span id=""idcalcToshuRuikeiKingaku_Y" & XIdx_Y & """ class=""calcToshuRuikeiKingaku"">" & FormatNumber(aparrMeisaiData(27,XIdx_Y), 0, -1, 0, -1) & "</span>"
                        xDisplayDetailAreaFlag = True
                    Case CON_ZENSHURUIKEISURYO      '前週累計数量
                        xClassMeisai = "ZENSHURUIKEISURYO_Meisai ZENSHURUIKEISURYO_Width"
                        xControl = aparrMeisaiData(28,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                    Case CON_ZENSHURUIKEIKINGAKU    '前週累計金額
                        xClassMeisai = "ZENSHURUIKEIKINGAKU_Meisai ZENSHURUIKEIKINGAKU_Width"
                        xControl = FormatNumber(aparrMeisaiData(29,XIdx_Y), 0, -1, 0, -1)
                        xDisplayDetailAreaFlag = True
                    Case CON_HATCHUTANICD                       '発注単位CD
                        xClassMeisai = "HATCHUTANICD_Meisai HATCHUTANICD_Width"
                    Case CON_HATCHUTANI                         '発注単位名称
                        xClassMeisai = "HATCHUTANI_Meisai HATCHUTANI_Width"
                        xControl = aparrMeisaiData(30,XIdx_Y)
                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then
                            xDisplayDetailAreaFlag = True
                        End If
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_HATCHUTANKA                        '発注単価
                        xClassMeisai = "HATCHUTANKA_Meisai HATCHUTANKA_Width"
                        xControl = Fix((aparrMeisaiData(31,XIdx_Y)+0.005)*100)/100
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_TANKATANI                          '単価単位名称
                        xClassMeisai = "TANKATANI_Meisai TANKATANI_Width"
                        xControl = aparrMeisaiData(32,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_TANKA                              '単価
                        xClassMeisai = "TANKA_Meisai TANKA_Width"
                        xControl = aparrMeisaiData(33,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_SHIIRESAKICD                       '仕入先CD
                        xClassMeisai = "SHIIRESAKICD_Meisai SHIIRESAKICD_Width"
                    Case CON_SHIIRESAKIMEI                      '仕入先名称
                        xClassMeisai = "SHIIRESAKIMEI_Meisai SHIIRESAKIMEI_Width"
                        xControl = aparrMeisaiData(34,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_DAIBUNRUICD                        '大分類CD
                        xClassMeisai = "DAIBUNRUICD_Meisai DAIBUNRUICD_Width"
                    Case CON_DAIBUNRUIMEI                       '大分類名称
                        xClassMeisai = "DAIBUNRUIMEI_Meisai DAIBUNRUIMEI_Width"
                        xControl = aparrMeisaiData(35,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    Case CON_CHUBUNRUICD                        '中分類CD
                        xClassMeisai = "CHUBUNRUICD_Meisai CHUBUNRUICD_Width"
                    Case CON_CHUBUNRUIMEI                       '中分類名称
                        xClassMeisai = "CHUBUNRUIMEI_Meisai CHUBUNRUIMEI_Width"
                        xControl = aparrMeisaiData(36,XIdx_Y)
                        xDisplayDetailAreaFlag = True
                        If CLng(apShimeJikiKubun) = 1 Then
                            xRowSpan = "rowspan = 2"
                        End If
                    End Select%>
                    
                    <%If Len(xClassMeisai) Then
                        If xDisplayDetailAreaFlag And (Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC) Then
                            '詳細エリアに表示する項目を配列に保持
                            If IsArray(xDetailAreaValue) Then
                                Redim Preserve xDetailAreaValue(Ubound(xDetailAreaValue)+1)
                            Else
                                Redim xDetailAreaValue(0)
                            End If
                            xDetailAreaValue(Ubound(xDetailAreaValue)) = xControl
                        ElseIf cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            If xBeforeShokuzaiCD <> xShokuzaiCD Then
                                '食材CDブレイク時に色を変える
                                If xClassRowColor = "cell_field" Then
                                    xClassRowColor = "cell_field_odd"
                                    xStyleRowColor = ""
                                Else
                                    xClassRowColor = "cell_field"
                                    xStyleRowColor = " style='background-color:#E6E6FA'" '一部の環境でIE8の場合、グラデーションが効かない場合がある対策
                                End If
                                xBeforeShokuzaiCD = xShokuzaiCD
                            End If
                            
                            '基点日含む1週間の場合は1週間分まとめて表示するのでここでは表示しない
                            If CLng(aparrHatchuHyojiKomoku(0,XIdx_X)) <> CON_KITEMBIFUKUMU1SHUKAN Then
                                
                                If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then
                                    If Len(xShokuzaiBackColor) Then%>
                                        <!--オーダーブックで食材に色が設定されている場合-->
                                      <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                                            <td class="<%= xClassMeisai & " " & xClassRowColor%>" & <%=xShokuzaiBackColor %> & <%=xRowSpan%>>
                                      <%Else%>
                                            <td class="<%= xClassMeisai%>" & <%=xShokuzaiBackColor %> & <%=xRowSpan%>>
                                      <%End If%>
                                                <%=xControl%>
                                            </td>
                                    <%Else%>
                                        <td class="<%= xClassRowColor & " " & xClassMeisai%>" <%=xRowSpan%> <%=xStyleRowColor%>>
                                            <%=xControl%>
                                        </td>
                                    <%End If
                                End If
                            End If
                        End If
                        
                        If CLng(aparrHatchuHyojiKomoku(0,XIdx_X)) = CON_KITEMBIFUKUMU1SHUKAN And cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                            'PCの場合かつ基点日含む1週間の場合
                            For xIdx = 0 To 6
                                If IsKakuteiNyuryoku(aparrMeisaiData(4 + xIdx,XIdx_Y)) Then%>
                                    <td class="<%= xClassRowColor & " KITEMBIFUKUMU1SHUKAN_Meisai KITEMBIFUKUMU1SHUKAN_Width EstablishedCellBackground"%>">
                              <%ElseIf CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) = -1 Then%>
                                    <td class="<%= xClassRowColor & " KITEMBIFUKUMU1SHUKAN_Meisai KITEMBIFUKUMU1SHUKAN_Width FoodNotAvailableCellBackground"%>">
                              <%Else%>
                                    <td class="<%= xClassRowColor & " KITEMBIFUKUMU1SHUKAN_Meisai KITEMBIFUKUMU1SHUKAN_Width"%>" <%=xStyleRowColor%>>
                              <%End If%>
                                <span id='idUpdateMark_X<%=xIdx%>_Y<%=XIdx_Y%>' class='UpdateMark_<%=xIdx%> BoldRed'><%=aparrMeisaiData(11 + xIdx,XIdx_Y)%></span>
                              <%If CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) > 0 Then
                                '納品日0～納品日6 > 0 の場合はtext表示%>  
                                    <input type='text' id='idHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='HATCHURYO_text txtNum6 clsBumonHatchuryo_<%=xIdx%>' maxlength='9' value='<%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),0)%>'/>
                              <%Else
                                    '納品日0～納品日6 = 0 の場合はlabel表示%>
                                    <%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),aparrMeisaiData(39 + xIdx,XIdx_Y))%>
                                    <input type='hidden' id='idHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsBumonHatchuryo_<%=xIdx%>' value='<%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),aparrMeisaiData(39 + xIdx,XIdx_Y))%>'/>
                              <%End If%>
                                </td>
                          <%Next
                        End If%>
                  <%End If
                Next 'xIdx_X
                
                If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                    'タブレット・スマホの場合、各食材の詳細部を生成
                    xDetailAreaHtml = ""
                    xDetailAreaHtml = xDetailAreaHtml & "<table class=""SHOKUZAIMEI_Detail_Table"">"
                    xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                    xDetailAreaHtml = xDetailAreaHtml & "<td>"
                    xDetailAreaHtml = xDetailAreaHtml & "<table>"
                    If IsArray(xDetailAreaHeader) Then
                        For xIdx = 0 To Ubound(xDetailAreaHeader)
                            xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                            xDetailAreaHtml = xDetailAreaHtml & "<td>" & xDetailAreaHeader(xIdx) & "</td>"
                            xDetailAreaHtml = xDetailAreaHtml & "<td>：</td>"
                            xDetailAreaHtml = xDetailAreaHtml & "<td>" & xDetailAreaValue(xIdx) & "</td>"
                            xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                        Next
                    End If
                    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET then
                        'タブレットの時は食材リンクとOBリンクは右の列に表示する
                        xDetailAreaHtml = xDetailAreaHtml & "</table>"
                        xDetailAreaHtml = xDetailAreaHtml & "</td>"
                    End If
                    
                    If (apTekiyo_DisplayFlag Or apShokuNoAnshin_DisplayFlag Or apObSettei_DisplayFlag) Then
                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET then
                            'タブレットの時は食材リンクとOBリンクは右の列に表示する
                            xDetailAreaHtml = xDetailAreaHtml & "<td style=""vertical-align: top;"">"
                            xDetailAreaHtml = xDetailAreaHtml & "<table>"
                        End If
                        If (apTekiyo_DisplayFlag Or apShokuNoAnshin_DisplayFlag) Then
                            xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                            If (apTekiyo_DisplayFlag And apShokuNoAnshin_DisplayFlag) Then
                                xDetailAreaHtml = xDetailAreaHtml & "<td><span class=""SHOKUZAIMEI_Meisai_link clsShokuzaiLink"">摘要入力/食の安心</span></td>"
                            ElseIf (apTekiyo_DisplayFlag And Not apShokuNoAnshin_DisplayFlag) Then
                                xDetailAreaHtml = xDetailAreaHtml & "<td><span class=""SHOKUZAIMEI_Meisai_link clsShokuzaiLink"">摘要入力</span></td>"
                            ElseIf (Not apTekiyo_DisplayFlag And apShokuNoAnshin_DisplayFlag) Then
                                xDetailAreaHtml = xDetailAreaHtml & "<td><span class=""SHOKUZAIMEI_Meisai_link clsShokuzaiLink"">食の安心</span></td>"
                            End If
                            xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                        Else
                            xDetailAreaHtml = xDetailAreaHtml & "<span class=""clsShokuzaiLink""></span>"
                        End If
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
                        If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET then
                            'タブレットの時は食材リンクとOBリンクは右の列に表示する
                            xDetailAreaHtml = xDetailAreaHtml & "</table>"
                            xDetailAreaHtml = xDetailAreaHtml & "</td>"
                        End If
                    End If
                    xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                    xDetailAreaHtml = xDetailAreaHtml & "</table>"
                    
                    If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE then
                        'スマートフォンの場合、詳細エリアに発注量を表示
                        If CLng(apShimeJikiKubun) = 1 Then
                            'M_発注ｺﾝﾄﾛｰﾙ.発注入力ﾃﾞｰﾀの締時機 = 1(納品日に関係無く、締時間のタイミングで締める)の場合のみ表示
                            xDetailAreaHtml = xDetailAreaHtml & "<div style=""text-align:right"">上段：発注量　下段：締済量<div>"
                        End If
                        xDetailAreaHtml = xDetailAreaHtml & "<table width=""100%"" class=""tbl_radius tbl_shadow"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<col width=""12.5%"">"
                        xDetailAreaHtml = xDetailAreaHtml & "<colgroup>"
                        xDetailAreaHtml = xDetailAreaHtml & "</colgroup>"
                        xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                        For xIdx = -1 To 6
                            
                            If xIdx = -1 Then
                                '基点日前日
                                xClassHeaderDatePart = " past_BackgroundColor"
                            Else
                                Select Case apWeekDayColorDivisionTable(0,xIdx)
                                Case 0  '平日
                                    xClassHeaderDatePart = " sub_cell_header"
                                Case 1  '土曜日
                                    xClassHeaderDatePart = " Saturday_BackgroundColor"
                                Case 2  '日祝日
                                    xClassHeaderDatePart = " Holiday_BackgroundColor"
                                End Select
                                xClassHeaderDatePart = xClassHeaderDatePart & " clsDatePart"
                            End If
                            
                            xDetailAreaHtml = xDetailAreaHtml & "<td class="" " & xClassHeaderDatePart & " cell_center"" style=""font-size:10pt;height:25px;"">" & Format(DateAdd("d",xIdx,Request("strKitembi")),"mm/dd")
                            xDetailAreaHtml = xDetailAreaHtml & "</td>"
                        Next
                        xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                        xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                        For xIdx = -1 To 6
                            If xIdx = -1 Then
                                '基点日前日
                                xDetailAreaHtml = xDetailAreaHtml & "<td id=""idDispHatchuryo_X" & xIdx & "_Y" & XIdx_Y & """ class=""cell_right cell_field"" style=""font-size:10pt;height:25px;"">" & afDispHatchuryo("",aparrMeisaiData(19 + xIdx,XIdx_Y),aparrMeisaiData(39 + xIdx,XIdx_Y))
                            Else
                                If CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) = -1 Then
                                    xDetailAreaHtml = xDetailAreaHtml & "<td class=""cell_right FoodNotAvailableCellBackground"" style=""font-size:10pt;height:25px;"">" & afDispHatchuryo("",aparrMeisaiData(19 + xIdx,XIdx_Y),aparrMeisaiData(39 + xIdx,XIdx_Y))
                                Else
                                    xDetailAreaHtml = xDetailAreaHtml & "<td id=""idDispHatchuryo_X" & xIdx & "_Y" & XIdx_Y & """ class=""cell_right cell_field"" style=""font-size:10pt;height:25px;"">" & afDispHatchuryo("",aparrMeisaiData(19 + xIdx,XIdx_Y),aparrMeisaiData(39 + xIdx,XIdx_Y))
                                End If
                            End If
                            xDetailAreaHtml = xDetailAreaHtml & "</td>"
                        Next
                        xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                        
                        If CLng(apShimeJikiKubun) = 1 Then
                            '発注データをプールしない場合
                            xDetailAreaHtml = xDetailAreaHtml & "<tr>"
                            For xIdx = -1 To 6
                                If xIdx = -1 Then
                                    '基点日前日
                                    xDetailAreaHtml = xDetailAreaHtml & "<td class=""cell_field cell_right"" style=""font-size:10pt;height:25px;"">" & afDispHatchuryo("",aparrMeisaiData(39 + xIdx,XIdx_Y),0)
                                Else
                                    If CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) = -1 Then
                                        xDetailAreaHtml = xDetailAreaHtml & "<td class=""cell_right FoodNotAvailableCellBackground"" style=""font-size:10pt;height:25px;"">" & afDispHatchuryo("",aparrMeisaiData(39 + xIdx,XIdx_Y),0)
                                    Else
                                        xDetailAreaHtml = xDetailAreaHtml & "<td class=""cell_field cell_right"" style=""font-size:10pt;height:25px;"">" & afDispHatchuryo("",aparrMeisaiData(39 + xIdx,XIdx_Y),0)
                                    End If
                                End If
                                xDetailAreaHtml = xDetailAreaHtml & "</td>"
                            Next
                            xDetailAreaHtml = xDetailAreaHtml & "</tr>"
                        End If
                        xDetailAreaHtml = xDetailAreaHtml & "</table>"
                    End If
                    xDetailAreaValue = Empty
                End If
                %>
                
                <!--PC以外(タブレット・スマホ)の明細部-->
                <%If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then
                    If CLng(apShimeJikiKubun) = 1 Then
                        xRowSpan = "rowspan = 2"
                    End If%>
                    <div>
                        <%If Len(aparrMeisaiData(50,XIdx_Y)) Then %>
                            <!--食材表示色指定がある場合-->
                            <table class="tbl_radius tbl_shadow" style='background-color:<%=aparrMeisaiData(50,XIdx_Y)%>;'>
                        <%Else%>
                            <table class="tbl_radius tbl_shadow tbl_foodmeisai">
                        <%End If%>
                            <colgroup>
                                <col width="5%">
                                <col width="50%">
                                <col width="30%">
                                <col width="25%">
                            </colgroup>
                            <tr>
                                <td>
                                    <button class='disabledSwitchBtn');><font class='clsTriangle'>▼</font></button>
                                </td>
                                <td>
                                    <span class='clsShokuzaiMeisho'><%=aparrMeisaiData(1,XIdx_Y)%></span>
                                    <%If cfTryCLng(aparrMeisaiData(3,XIdx_Y),1) <> 1 Then%>
                                        <span class='IRISU_Meisai_Smartphone'>(入数:<%=aparrMeisaiData(3,XIdx_Y)%>)</span>
                                    <%End If%>
                                </td>
                                <td>
                                    <!--配送パターン名称-->
                                    <%=aparrMeisaiData(2,XIdx_Y)%>
                                </td>
                                <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then%>
                                    <td>
                                        当週累計:<span id='idcalcToshuRuikeiSuryo_Y<%=XIdx_Y%>' class="calcToshuRuikeiSuryo"><%=aparrMeisaiData(26,XIdx_Y)%></span>
                                    </td>
                                <%End If%>
                            </tr>
                            <tr>
                                <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then%>
                                    <td colspan=4>
                                <%Else%>
                                    <td colspan=3>
                                <%End If%>
                                    <div class='clsDetail'></div>
                                </td>
                            </tr>
                        </table>
                        
                        <div>
                            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then%>
                                <!--タブレットの場合-->
                                <!--発注単位-->
                                <table class='tbl_radius tbl_shadow' style="width:100%;">
                                    <tr>
                                        <td class="cell_field cell_center LeftOfDateWidth" <%=xRowSpan%>>
                                            <%=aparrMeisaiData(30,XIdx_Y)%>
                                        </td>
                                        <td width="*">
                                            <table width="100%" style="table-layout:fixed;">
                                                <tr>
                                                    <!--基点日前日発注量-->
                                                    <td class="cell_field cell_right">
                                                        <%=afDispHatchuryo("",aparrMeisaiData(18,XIdx_Y),aparrMeisaiData(38,XIdx_Y))%>
                                                    </td>
                                                    <%
                                                    For xIdx = 0 To 6
                                                        xTempTdClass = ""
                                                        If IsKakuteiNyuryoku(aparrMeisaiData(4 + xIdx,XIdx_Y)) Then
                                                            xTempTdClass = "EstablishedCellBackground"
                                                        ElseIf CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) = -1 Then
                                                            xTempTdClass = "FoodNotAvailableCellBackground"
                                                        Else
                                                            xTempTdClass = "cell_field"
                                                        End If
                                                    %>
                                                    <td class="cell_right <% = xTempTdClass %> clearfix">
                                                        <span id="idUpdateMark_X<%=xIdx%>_Y<%=XIdx_Y%>"  class="UpdateMark_<%=xIdx%> BoldRed" style="font-size:11px;display:inline-block;vertical-align:top;"><%=aparrMeisaiData(11+xIdx,XIdx_Y)%></span>
                                                        <!-- 発注量 -->
                                                        <% If CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) > 0 Then '納品日0～納品日6 > 0 の場合はtext表示 %>
                                                        <div id="lblHacchuAmount_X<%=xIdx%>_Y<%=XIdx_Y%>" class="numberArea clsBumonHatchuryo_<%=xIdx%>" style="width:70%;height:18px;display:inline-block;vertical-align:bottom;">
                                                            <%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),0)%>
                                                        </div>
                                                        <input type="hidden" id="idHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>" class="HATCHURYO_text"
                                                         value="<%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),0)%>"/>
                                                        <% Else                                               '納品日0～納品日6 = 0 の場合はlabel表示 %>
                                                        <%=afDispHatchuryo("",aparrMeisaiData(19 + xIdx,XIdx_Y),aparrMeisaiData(39 + xIdx,XIdx_Y))%>
                                                        <input type="hidden" id="idHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>"
                                                         value="<%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),aparrMeisaiData(39 + xIdx,XIdx_Y))%>"/>
                                                        <% End If %>
                                                    </td>
                                                    <%
                                                    Next
                                                    %>
                                                </tr>
                                                <%If CLng(apShimeJikiKubun) = 1 Then%>
                                                    <!--発注データをプールしない場合-->
                                                    <tr>
                                                        <!--基点日前日発注量-->
                                                        <td class="cell_field cell_right">
                                                            <%=afDispHatchuryo("",aparrMeisaiData(38,XIdx_Y),0)%>
                                                        </td>
                                                        <%For xIdx = 0 To 6
                                                            If CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) = -1 Then%>
                                                                <td class="cell_right FoodNotAvailableCellBackground">
                                                            <%Else%>
                                                                <td class="cell_field cell_right">
                                                            <%End If%>
                                                                <%=afDispHatchuryo("",aparrMeisaiData(39 + xIdx,XIdx_Y),0)%>
                                                            </td>
                                                        <%Next%>
                                                    </tr>
                                                <%End If%>
                                            </table>
                                        </td>
                                        <td class="cell_field RightOfDateWidth" <%=xRowSpan%>>
                                            <input type='button' class='btnPlus' style='background-color:lightgray;'  value='＋' />
                                            <input type='button' class='btnMinus' style='background-color:lightgray;'  value='－' />
                                        </td>
                                    </tr>
                                </table>
                            <%Else%>
                                <!--スマホの場合-->
                                <!--当週累計-->
                                <table class='tbl_radius tbl_shadow' style="width:100%;">
                                    <tr>
                                        <!--当週累計-->
                                        <td nowrap width="100px">
                                            <span class='HatchuRowFontSize'>当週累計：<span id='idcalcToshuRuikeiSuryo_Y<%=XIdx_Y%>' class="calcToshuRuikeiSuryo"><%=aparrMeisaiData(26,XIdx_Y)%></span></span>
                                        </td>
                                        <%For xIdx = 0 To 6
                                            If xIdx = 0 Then
                                                xClassDisp = ""
                                            Else
                                                xClassDisp = " nodisp"
                                            End If
                                            If CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) > 0 Then
                                                xGray = ""
                                                xDisabled = ""
                                            Else
                                                xGray = "background-color:#D0D0D0;"
                                                xDisabled = "_Disabled"
                                            End If%>
                                            <!--発注量-->
                                            <td nowrap class="clsTdHatchuZumiRyo_<%=xIdx%> <%=xClassDisp%> cell_right clearfix" <%=xRowSpan%> width="80px">
                                                <span id="idUpdateMark_X<%=xIdx%>_Y<%=XIdx_Y%>" class="UpdateMark_<%=xIdx%> BoldRed" style="float:left;font-size:9pt;"><%=aparrMeisaiData(11 + xIdx,XIdx_Y)%></span>
                                                <div id="lblHacchuAmount_X<%=xIdx%>_Y<%=XIdx_Y%><%=xDisabled%>" class="numberArea clsBumonHatchuryo_<%=xIdx%>" style="float:left;width:60px;height:15px;font-size:9pt;<%=xGray%>">
                                                    <%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),0)%>
                                                </div>
                                                <input type="hidden" id="idHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>" class="HATCHURYO_text"
                                                 value="<%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),0)%>" />
                                            </td>
                                        <%Next%>
                                        <!--発注単位-->
                                        <td nowrap <%=xRowSpan%>>
                                            <span class='HatchuRowFontSize'><%=aparrMeisaiData(30,XIdx_Y)%></span>
                                        </td>
                                        <!--＋ーボタン-->
                                        <%If CBool(Request("blnDisplayButton")) Then %>
                                            <td nowrap <%=xRowSpan%> width="15%">
                                                <input type='button' class='btnPlus' style='background-color:lightgray;'  value='＋' />
                                                <input type='button' class='btnMinus' style='background-color:lightgray;'  value='－' />
                                            </td>
                                        <%End If%>
                                    </tr>
                                    <%If CLng(apShimeJikiKubun) = 1 Then%>
                                        <tr>
                                            <%For xIdx = 0 To 6
                                                If xIdx = 0 Then
                                                    xClassDisp = ""
                                                Else
                                                    xClassDisp = " nodisp"
                                                End If
                                                '発注データをプールしない場合%>
                                                <!--発注済量-->
                                                <td nowrap class='clsTdHatchuZumiRyo_<%=xIdx%> <%=xClassDisp%>'>
                                                    <span class='HatchuRowFontSize'>発注済量：<%=aparrMeisaiData(39 + xIdx,XIdx_Y)%></span>
                                                </td>
                                            <%Next%>
                                        </tr>
                                    <%End If%>
                                </table>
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
                <input type='hidden' id='idhidNohimbi_Y<%=xIdx_Y%>'           class='clshidNohimbi'            value='<%=xNohimbi%>'                  />  <!--納品日-->
                <input type='hidden' id='idhidShokuzaiCD_Y<%=xIdx_Y%>'        class='clshidShokuzaiCD'         value='<%=xShokuzaiCD%>'               />  <!--食材CD-->
                <input type='hidden' id='idhidShiiresakiCD_Y<%=xIdx_Y%>'      class='clshidShiiresakiCD'       value='<%=xShiiresakiCD%>'             />  <!--仕入先CD-->
                <input type='hidden' id='idhidHaisoBumonCD_Y<%=xIdx_Y%>'      class='clshidHaisoBumonCD'       value='<%=xHaisoBumonCD%>'             />  <!--配送部門CD-->
                <input type='hidden' id='idhidHaisoPatternCD_Y<%=xIdx_Y%>'    class='clshidHaisoPatternCD'     value='<%=xHaisoPatternCD%>'           />  <!--配送パターンCD-->
                <input type='hidden' id='idhidKaishibi_Y<%=xIdx_Y%>'          class='clshidKaishibi'           value='<%=aparrMeisaiData(65,XIdx_Y)%>'/>  <!--開始日-->
                <input type='hidden' id='idhidTekiyoKubun_Y<%=xIdx_Y%>'       class='clshidTekiyoKubun'        value='<%=aparrMeisaiData(56,XIdx_Y)%>'/>  <!--摘要区分-->
                <input type='hidden' id='idhidGyoshaShokuzaiCD_Y<%=xIdx_Y%>'  class='clshidGyoshaShokuzaiCD'   value='<%=aparrMeisaiData(57,XIdx_Y)%>'/>  <!--業者食材CD-->

                <!--DB登録用納品日毎のhidden項目-->
                <%For xIdx = 0 To 6%>
                    <input type='hidden' id='idBeforeHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsBeforeHatchuryo_<%=xIdx%>' value='<%=afDispHatchuryo(aparrMeisaiData(11 + xIdx,XIdx_Y),aparrMeisaiData(19 + xIdx,XIdx_Y),0)%>'/>         <!--編集前発注量-->
                    <input type='hidden' id='idKensakujiHatchuryo_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsKensakujiHatchuryo_<%=xIdx%>' value='<%=afDispKensakujiHatchuryo(aparrMeisaiData(58 + xIdx,XIdx_Y))%>'/>   <!--検索時発注量-->
                    <input type='hidden' id='idHatchuKingaku_X<%=xIdx%>_Y<%=XIdx_Y%>' class='clsHatchuKingaku_<%=xIdx%>'/>                                                                                      <!--発注金額(入力チェック用)-->
                <%Next%>
                
                <!--合計金額計算用のhidden項目-->
                <input type='hidden' id='idhidHatchuTanka_Y<%=xIdx_Y%>'       class='clshidHatchuTanka'        value='<%=xHatchuTanka%>'              />  <!--発注単価-->
                <input type='hidden' id='idhidToshuRuikeiKingaku_Y<%=xIdx_Y%>'class='clshidKingaku'            value='<%=xKingaku%>'                  />  <!--当週累計金額-->
                
                <!--発注量入力チェック用のhidden項目-->
                <input type='hidden' id='idhidHatchuryoSeigensu_Y<%=xIdx_Y%>'           class='clshidHatchuryoSeigensu'  value='<%=aparrMeisaiData(51,XIdx_Y)%>'/>  <!--発注量制限数-->
                <input type='hidden' id='idhidShosuHatchu_Y<%=xIdx_Y%>'                class='clshidShosuHatchu'        value='<%=aparrMeisaiData(52,XIdx_Y)%>'/>  <!--小数発注-->
                <input type='hidden' id='idhidHatchuryoSeigensuWeekly_Y<%=xIdx_Y%>'                                     value='<%=aparrMeisaiData(66,XIdx_Y)%>'/>  <!--週間発注量制限数-->
                <input type='hidden' id='idhidHatchuShimezumiryoWeekly_Y<%=xIdx_Y%>'                                    value='<%=aparrMeisaiData(46,XIdx_Y)%>'/>  <!--当週累計発注締済量-->
                <input type='hidden' id='idhidOtherHaisoPatternHatchuryo_Y<%=xIdx_Y%>'  class='clsOtherHatchuryo_<%=xShokuzaiCD %>'  value='<%=aparrMeisaiData(67,XIdx_Y)%>'/>  <!--他配送ﾊﾟﾀｰﾝ当週発注量-->
            </tr>
            
            <%If CLng(apShimeJikiKubun) = 1 And cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                <!--発注データをプールしない場合かつPCの場合-->
                <tr>
                  <%For xIdx_X = 0 To Ubound(aparrHatchuHyojiKomoku,2)
                        xClassMeisai = ""
                        xControl = ""
                        xShokuzaiBackColor = ""
                        xDisplayDetailAreaFlag = False
                        
                        Select Case CLng(aparrHatchuHyojiKomoku(0,XIdx_X))
                        Case CON_KITEMBIZENJITSU        '基点日前日
                            xClassMeisai = "KITEMBIZENJITSU_Meisai KITEMBIZENJITSU_Width"
                            xControl = afDispHatchuryo("",aparrMeisaiData(38,XIdx_Y),0)
                        Case CON_KITEMBIFUKUMU1SHUKAN   '基点日含む1週間
                            xClassMeisai = "KITEMBIFUKUMU1SHUKAN_Meisai KITEMBIFUKUMU1SHUKAN_Width"
                            If CLng(aparrMeisaiData(4,XIdx_Y)) = -1 Then
                                xClassMeisai = xClassMeisai & " FoodNotAvailableCellBackground"  '食材使用不可背景色を設定
                            End If
                            xControl = afDispHatchuryo("",aparrMeisaiData(39,XIdx_Y),0)
                        Case CON_TOSHURUIKEISURYO       '当週累計数量
                            xClassMeisai = "TOSHURUIKEISURYO_Meisai TOSHURUIKEISURYO_Width"
                            xControl = aparrMeisaiData(46,XIdx_Y)
                        Case CON_TOSHURUIKEIKINGAKU     '当週累計金額
                            xClassMeisai = "TOSHURUIKEIKINGAKU_Meisai TOSHURUIKEIKINGAKU_Width"
                            xControl = FormatNumber(aparrMeisaiData(47,XIdx_Y), 0, -1, 0, -1)
                        Case CON_ZENSHURUIKEISURYO      '前週累計数量
                            xClassMeisai = "ZENSHURUIKEISURYO_Meisai ZENSHURUIKEISURYO_Width"
                            xControl = aparrMeisaiData(48,XIdx_Y)
                        Case CON_ZENSHURUIKEIKINGAKU    '前週累計金額
                            xClassMeisai = "ZENSHURUIKEIKINGAKU_Meisai ZENSHURUIKEIKINGAKU_Width"
                            xControl = FormatNumber(aparrMeisaiData(49,XIdx_Y), 0, -1, 0, -1)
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
                            Else
                                If xBeforeShokuzaiCD <> xShokuzaiCD Then
                                    '食材CDブレイク時に色を変える
                                    If xClassRowColor = "cell_field" Then
                                        xClassRowColor = "cell_field_odd"
                                        xStyleRowColor = " style='height:20px;'"
                                    Else
                                        xClassRowColor = "cell_field"
                                        xStyleRowColor = " style='height:20px;background-color:#E6E6FA'" '一部の環境でIE8の場合、グラデーションが効かない場合がある対策
                                    End If
                                    xBeforeShokuzaiCD = xShokuzaiCD
                                End If
                                
                                If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then%>
                                    <td class="<%= xClassRowColor & " " & xClassMeisai%>" style='height:20px;' <%=xStyleRowColor%>>
                                        <%=xControl%>
                                    </td>
                                <%End If
                            End If
                            
                            If CLng(aparrHatchuHyojiKomoku(0,XIdx_X)) = CON_KITEMBIFUKUMU1SHUKAN Then
                                '基点日含む1週間の場合
                                For xIdx = 1 To 6
                                    If CLng(aparrMeisaiData(4 + xIdx,XIdx_Y)) = -1 Then%>
                                        <td class="<%= xClassRowColor & " KITEMBIFUKUMU1SHUKAN_Meisai KITEMBIFUKUMU1SHUKAN_Width FoodNotAvailableCellBackground"%>" style='height:20px;' <%=xStyleRowColor%>>
                                    <%Else%>
                                        <td class="<%= xClassRowColor & " KITEMBIFUKUMU1SHUKAN_Meisai KITEMBIFUKUMU1SHUKAN_Width"%>" style='height:20px;' <%=xStyleRowColor%>>
                                    <%End If%>
                                        <%=afDispHatchuryo("",aparrMeisaiData(39 + xIdx,XIdx_Y),0)%>
                                    </td>
                              <%Next
                            End If
                        End If
                    Next 'xIdx_X%>
                </tr>
            <%End If%>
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
    <input type=hidden id='hidShokuNoAnshin_DisplayFlag'    value='<%=apShokuNoAnshin_DisplayFlag%>'/>      <!--食の安心情報表示フラグ-->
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
    <input type=hidden id='hidKitembi'                          value='<%=Request("strKitembi")%>' />                           <!--基点日-->
    <input type=hidden id='hidShoriMode'                        value='<%=Request("intShoriMode")%>' />                         <!--処理モード(検索・発注入力済検索)-->
    <input type=hidden id='hidDisplayButton'                    value='<%=Request("blnDisplayButton")%>' />                     <!--入力補助-->
    <input type=hidden id='hidInputCheckNGFlag'                 value='false' />                                                <!--入力チェックNGフラグ-->
    <input type=hidden id='hidBumonCD'                          value=<%cwStr(apBumonCD)%> />                                   <!--部門CD-->
    </div>

<script type="text/javascript">
<!--
$(function () {
    
    //合計金額計算
    asCalcGoukeiKingaku();
    <%
    '**********************************************
    '* 紐づけ関連の処理
    '**********************************************
    %>
    if (cfEqDeviceType(G_CON_DEVICE_PC)) {
        <%'ＰＣの場合'%>
        //発注量テキストblur時処理
        $(".HATCHURYO_text").blur(function() {
            var xId = $(this).attr("id")
            var xIdx_X = xId.substr(xId.lastIndexOf("_X") + 2,1);   //横インデックス
            var xIdx_Y = xId.substring(xId.lastIndexOf("_Y") + 2);  //縦インデックス
            afProcessOfChengeAtTheTimeOfHatchuryo(xIdx_X, xIdx_Y);
        });
        
        //発注量キーダウン時処理(フォーカス遷移処理・↓→)
        $(".HATCHURYO_text").keydown(function (e) {
            if (cfIsKeyPressEnter(e)) {
                //Enter押下時
                var MAX_IDX_Y = $("#hidMeisaiDataCount").val()-0;
                var xId = $(this).attr("id")
                var xIdx_X = xId.substr(xId.lastIndexOf("_X") + 2,1)-0;   //横インデックス
                var xIdx_Y = xId.substring(xId.lastIndexOf("_Y") + 2)-0;  //縦インデックス
                var $xNext;
                
                if (!cfEqBrowserType(G_CON_BROWSER_IE) && !afProcessOfChengeAtTheTimeOfHatchuryo(xIdx_X, xIdx_Y)) {
                    return false;
                }
                for (var xTmpIdxY = xIdx_Y+1; xTmpIdxY <= MAX_IDX_Y; xTmpIdxY++) {
                    if (xTmpIdxY == MAX_IDX_Y) {
                        //一番下がtextでない場合次の列へ
                        xTmpIdxY = 0;
                        xIdx_X++;
                        
                        if (xIdx_X == 7) {
                            //最後の列の場合
                            <% If xVisibleBtnNext = "visible" Then %>
                            //次のページボタンが表示されている場合、次のページボタンへフォーカスを移動
                            $("#imgMeisai_PageNext").focus();
                            e.preventDefault();
                            <% End If %>
                            break;
                        } else {
                            //一番上までスクロール
                            scrollTo(document.body.scrollLeft,0);
                        }
                    }
                    $xNext = $("#idHatchuryo_X" + xIdx_X + "_Y" + xTmpIdxY);
                    if ($xNext.attr("type")=="text") {
                        //次の発注量へセットフォーカス
                        $xNext.focus();
                        e.preventDefault();
                        break;
                    }
                }
            }
        });
        
        //発注量フォーカス取得時処理
        $(".HATCHURYO_text").focus(function (e) {
            //選択状態にする
            $(this).select();
        });
        
        //項目説明レイヤ表示
        $(".spanDescriptionLink").click(function () {
            cfShowDescription(this, $(this).attr("id"));
        });
        
    } else {
        <%'スマートフォン・タブレットの場合'%>
        //数値入力用InputNumberの紐付設定
        var MAX_IDX_Y = <% = UBound(aparrMeisaiData,2) + 1 %>
        var MAX_IDX_X = 7
        apInputNumber.clearInput();
        for (var xIdx_Y = 0; xIdx_Y < MAX_IDX_Y; xIdx_Y++) {
            for (var xIdx_X = 0; xIdx_X < MAX_IDX_X; xIdx_X++) {
                var xValidate = (function(vIdx_X, vIdx_Y){
                    return function() {afProcessOfChengeAtTheTimeOfHatchuryo(vIdx_X, vIdx_Y);return true;}
                })(xIdx_X, xIdx_Y);
                var xOptions = {"fieldId": "idHatchuryo_X" + xIdx_X + "_Y" + xIdx_Y, "intlength":7, "declength":1, "name":"発注量", "AllowNegative":false, "validate": xValidate};
                apInputNumber.addInput("lblHacchuAmount_X" + xIdx_X + "_Y" + xIdx_Y, xOptions);
            }
        }
        
        //詳細エリア表示ボタン（▼）押下時処理
        $(".disabledSwitchBtn").click(function () {
            //入力チェックNGの場合はイベントをキャンセルする
            if ($("#hidInputCheckNGFlag").val() == "true") {
                return false;
            }
            var xIdx = $(".disabledSwitchBtn").index(this);
            $(".clsDetail").eq(xIdx).toggle();
            if ($(".clsDetail").eq(xIdx).css("display") == "none") {
                $(".clsTriangle").eq(xIdx).css("-webkit-transform", "rotate(-90deg)");
            } else {
                $(".clsTriangle").eq(xIdx).css("-webkit-transform", "rotate(0deg)");
            }
        });
        
        //＋ボタン押下時処理
        $(".btnPlus").click(function () {
            var xIdx_Y = $(".btnPlus").index(this);
            asOnClickHacchuAmountButton(xIdx_Y, 1);
        });
        
        //－ボタン押下時処理
        $(".btnMinus").click(function () {
            var xIdx_Y = $(".btnMinus").index(this);
            asOnClickHacchuAmountButton(xIdx_Y, -1);
        });
    }
    
    <%
    '**********************************************
    '* 表示前処理
    '**********************************************
    %>
    if (cfEqDeviceType(G_CON_DEVICE_PC)) {
        //最初の発注量項目にフォーカス移動
        setTimeout(function () {
            $(".HATCHURYO_text").eq(0).focus();
        }, 0);
    } else if (cfEqDeviceType(G_CON_DEVICE_TABLET)) {
        $(".numberArea").hide();
        $(".numberArea").removeClass("txtHatchuryoSelected");
        $(".numberArea").show();
        //$(".txtHatchuryoSelected").removeClass("txtHatchuryoSelected");
        // 日付を初期選択
        var xSelectValue = $("#idSelectedDayIndex").val()
        if (xSelectValue != undefined && xSelectValue != '') {
            $(".clsDatePart").eq($("#idSelectedDayIndex").val()).click();
        }
        
        //詳細エリアを非表示
        $(".clsDetail").hide();
    } else if (cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
        //
        if ($("#idSelectedDayIndex").val() != undefined) {
            asDispDate(0);
        }
        //詳細エリアを非表示
        $(".clsDetail").hide();
    }
});

<%
'************************************************************************
'*  JS関数名    : asCalcGoukeiKingaku
'*  機能概要    : 合計金額を計算
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'************************************************************************
%>
function asCalcGoukeiKingaku() {
    asCalcPageGoukeiKingaku();                                                                                  //表示中ページの合計金額を集計
    $('#hidHidePageGokeiKingaku').val($('#hidGokeiKingaku').val() - Number($('#hidPageGokeiKingaku').val()));   //表示中ページ以外の合計金額
    asCalcGassanKingaku();                                                                                      //発注/締済合計金額を計算
}

<%
'************************************************************************
'*  JS関数名    : asCalcPageGoukeiKingaku
'*  機能概要    : 表示中ページの合計金額を集計
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'************************************************************************
%>
function asCalcPageGoukeiKingaku() {
    var xMeisaiDataCount = Number($('#hidMeisaiDataCount').val());  //明細行数
    var xPageGoukeiKingaku = 0;
    for (var jIdx = 0; jIdx < xMeisaiDataCount ; jIdx++) {
        if (Number($('#idhidToshuRuikeiKingaku_Y'+jIdx).val()) != 0) {
            xPageGoukeiKingaku += Number($('#idhidToshuRuikeiKingaku_Y'+jIdx).val());
        }
    }
    $('#hidPageGokeiKingaku').val(xPageGoukeiKingaku);  //表示中ページの合計金額
}

<%
'************************************************************************
'*  JS関数名    : asCalcGassanKingaku
'*  機能概要    : 発注/締済合計金額を計算
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'************************************************************************
%>
function asCalcGassanKingaku() {
    $('#idGassanKingaku').text(cfNumericToCommaString(Number($('#hidGokeiKingaku').val()) + Number($('#hidShimeZumiGokeiKingaku').val())));
}

<%
'************************************************************************
'*  JS関数名    : afProcessOfChengeAtTheTimeOfHatchuryo
'*  機能概要    : 発注量変更時の処理
'*  引数        : vIdx_X：横インデックス(納品日)
'*              : vIdx_Y：縦インデックス(食材)
'*  戻り値      : true:入力チェックエラーでない、 false:入力チェックエラー
'*  備考        : 
'*  更新履歴    : Rev 16.11.10 数値入力用InputNumber導入（タブレット・スマートフォン） by 吉村
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'************************************************************************
%>
function afProcessOfChengeAtTheTimeOfHatchuryo(vIdx_X, vIdx_Y) {
    var $xHatchuryo   = $("#idHatchuryo_X" + vIdx_X + "_Y" + vIdx_Y)
    var xValHatchuryo = $xHatchuryo.val();                              //発注量
    var xHatchuTanka  = $("#idhidHatchuTanka_Y" + vIdx_Y).val() - 0;    //発注単価
    var xHatchuryo_First  = $("#idKensakujiHatchuryo_X" + vIdx_X + "_Y" + vIdx_Y).val(); //検索時の発注量
    var xHatchuryo_Before = $("#idBeforeHatchuryo_X" + vIdx_X + "_Y" + vIdx_Y).val(); //変更前の発注量（他配送ﾊﾟﾀｰﾝ発注量の計算に使用）
    
    $("#hidInputCheckNGFlag").val("false");
    
    //変更無い場合は抜ける
    if (xValHatchuryo == xHatchuryo_Before) {
        return true;
    }
    
    <%
    '**********************************************
    '* 納品日単位の計算等
    '**********************************************
    %>
    //発注量に変更があったら"＊" マークを表示する
    $("#idUpdateMark_X" + vIdx_X + "_Y" + vIdx_Y).text((xValHatchuryo == xHatchuryo_First) ? "" : "＊");
    
    //納品日毎の金額を計算(入力チェックで使用)
    if (isFinite(xValHatchuryo)) {
        $("#idHatchuKingaku_X" + vIdx_X + "_Y" + vIdx_Y).val(Math.ceil((xValHatchuryo - 0) * xHatchuTanka));
    }
    if (cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
        //スマートフォンの場合、詳細エリアの表に値を反映させる
        $("#idDispHatchuryo_X" + vIdx_X + "_Y" + vIdx_Y).text(xValHatchuryo);
    }
    
    <%
    '**********************************************
    '* 入力チェック
    '**********************************************
    %>
    if (!afCheckInputHatchuryo($xHatchuryo.get(0), "", vIdx_X, vIdx_Y)) {
        if (!cfEqBrowserType(G_CON_BROWSER_IE)) {
            $xHatchuryo.val(xHatchuryo_Before);
            $("#idUpdateMark_X" + vIdx_X + "_Y" + vIdx_Y).text((xHatchuryo_Before == xHatchuryo_First) ? "" : "＊");
            $("#lblHacchuAmount_X" + vIdx_X + "_Y" + vIdx_Y).text(xHatchuryo_Before);
        }
        $("#hidInputCheckNGFlag").val("true");
        if (cfEqDeviceType(G_CON_DEVICE_PC)) {
            $xHatchuryo.focus();
        }
        return false;
    }
    
    //変更無い時の抜ける用に1つ前の値を取っておく
    $("#idBeforeHatchuryo_X" + vIdx_X + "_Y" + vIdx_Y).val(xValHatchuryo);
    
    <%
    '**********************************************
    '* ワーク更新(非同期処理)
    '**********************************************
    %>
    asUpdateWorkHatchuryo(vIdx_X,vIdx_Y)
    
    <%
    '**********************************************
    '* 食材(1行)単位の計算等
    '**********************************************
    %>
    //合計発注量(入力発注量＋発注締済量)
    var xGokeiHatchuryo = 0;
    for (var xTmpIdx_X = 0; xTmpIdx_X <= 6; xTmpIdx_X++) {
        xGokeiHatchuryo += (($("#idHatchuryo_X" + xTmpIdx_X + "_Y" + vIdx_Y).val() - 0) * 10);
    }
    <%If CLng(apShimeJikiKubun) = 1  Then %>
    if (cfEqDeviceType(G_CON_DEVICE_TABLET) || cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
        //プールしない企業の場合（２段表示の場合）は締済数量を足す（※スマホ・タブレット時のみ）
        xGokeiHatchuryo += (($("#idhidHatchuShimezumiryoWeekly_Y" + vIdx_Y).val() - 0) * 10);
    }
    <%End If%>
    xGokeiHatchuryo = xGokeiHatchuryo / 10  //小数が入ると誤差が出るので10かけて足し算後に10で割る
    
    //当週累計数量
    $("#idcalcToshuRuikeiSuryo_Y" + vIdx_Y).text(xGokeiHatchuryo);
    
    //他配送ﾊﾟﾀｰﾝ合計発注量
    var xShokuzaiCd = $("#idhidShokuzaiCD_Y" + vIdx_Y).val();
    $(".clsOtherHatchuryo_" + xShokuzaiCd).each(function(){
        if ($(this).attr("id") != "idhidOtherHaisoPatternHatchuryo_Y" + vIdx_Y) {
            //同一食材の他配送ﾊﾟﾀｰﾝの合計発注量を計算する((現在の他配送ﾊﾟﾀｰﾝの合計発注量) + (変更後の発注量) - (変更前の発注量))
            $(this).val(($(this).val() - 0) + (xValHatchuryo - 0) - (xHatchuryo_Before - 0));
        }
    });
    
    //当週累計金額(当週累計数量 * 発注単価)
    var xToshuRuikeiKingaku = Math.ceil(xGokeiHatchuryo * 10 * xHatchuTanka / 10); //小数が入ると誤差が出るので10かけて足し算後に10で割る
    $("#idcalcToshuRuikeiKingaku_Y" + vIdx_Y).text(cfNumericToCommaString(xToshuRuikeiKingaku,0));
    $("#idhidToshuRuikeiKingaku_Y" + vIdx_Y).val(xToshuRuikeiKingaku);
    
    <%
    '**********************************************
    '* ページ単位の計算等
    '**********************************************
    %>
    //表示中ページの合計金額を集計
    asCalcPageGoukeiKingaku();
    
    <%
    '**********************************************
    '* 画面単位の計算等
    '**********************************************
    %>
    $("#hidGokeiKingaku").val(Number($("#hidPageGokeiKingaku").val()) + Number($("#hidHidePageGokeiKingaku").val()));   //発注合計金額を計算
    $("#idGoukeiKingaku").text(cfNumericToCommaString($("#hidGokeiKingaku").val()));
    
    //発注/締済合計金額 ： 発注合計金額 ＋ 発注締済合計金額
    asCalcGassanKingaku();
    
    //入力中データ存在フラグを有りにセットする
    $("#hidIsExistInputData").val("True");
    
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : asOnClickHacchuAmountButton
'*  機能概要    : 発注量変更ボタン（"＋" or "－"）押下時処理
'*  引数        : vIdx_Y：縦インデックス(食材)
'*              : vDiff   : 変更差分（1 or -1）
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.10 数値入力用InputNumber導入（タブレット・スマートフォン） by 吉村
'************************************************************************
%>
function asOnClickHacchuAmountButton(vIdx_Y, vDiff) {
    var xIdx_X = $("#idSelectedDayIndex").val();
    if (cfEqDeviceType(G_CON_DEVICE_TABLET)) {
        // 日付が選択されていない場合は抜ける
        if (xIdx_X == "") {
            return;
        }
    }
    // ターゲットが隠し項目の場合は抜ける
    if ($("#lblHacchuAmount_X" + xIdx_X + "_Y" + vIdx_Y).length == 0) {
        return;
    }
    var $xHatchuryo   = $("#idHatchuryo_X" + xIdx_X + "_Y" + vIdx_Y);
    var xValHatchuryo = $xHatchuryo.val();
    if (xValHatchuryo == "") {
        //未入力の場合
        if (vDiff > 0) {
            xValHatchuryo = vDiff;
        } else {
            return;
        }
    } else  {
        if (isFinite(xValHatchuryo)) {
            //数値の場合
            xValHatchuryo = ((xValHatchuryo - 0) * 10 + (vDiff * 10)) / 10;
            if (xValHatchuryo < 0) {
                xValHatchuryo = 0;
            }
        } else {
            //非数値の場合抜ける
            return;
        }
    }
    $xHatchuryo.val(xValHatchuryo);
    $("#lblHacchuAmount_X" + xIdx_X + "_Y" + vIdx_Y).text(xValHatchuryo);
    afProcessOfChengeAtTheTimeOfHatchuryo(xIdx_X, vIdx_Y);
}
// -->
</script>

<%
    Select Case cfGetDeviceTypeWithoutOS()
    Case G_CON_DEVICE_TABLET
    %>
<style type="text/css">
.cell_field {
    height: 37px;
}
</style>
    <%
    End Select
End Sub


'************************************************************************
'*  関数名      : asCreateHtml_UpdateResult()
'*  機能概要    : 更新結果HTMLを生成する
'*  引数        : 
'*              : 
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)　更新後メッセージ調整 by 小川
'************************************************************************
Sub asCreateHtml_UpdateResult()
    Dim xIdx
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
                引続き発注入力する場合、検索条件を指定して、検索実行ボタンを押してください。<br />
                入力済みの食材を確認する場合、発注入力済検索実行ボタンを押してください。
            <%Else%>
                引続き発注入力する場合、<br />
                条件表示ボタン押下後、<br />
                検索条件を指定して検索実行ボタンを押してください。<br />
                <br />
                入力済みの食材を確認する場合、<br />
                条件表示ボタン押下後、<br />
                発注入力済検索実行ボタンを押してください。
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
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_ErrorInformation(ByVal vErrorInfomation(),ByVal vErrorMessage)
    Dim xIdx
    
    If IsArray(vErrorInfomation) Then
    %>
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
'*  関数名      : asCreateHtml_HeaderDatePart()
'*  機能概要    : ヘッダ部日付HTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 1.27 新規作成 by 田坂
'************************************************************************
Sub asCreateHtml_HeaderDatePart()
Dim xIdx
Dim xClassHeaderDatePart
Dim xClassDisp
%>
    <input type="hidden" id="idSelectedDayIndex" value='<%=Request("intSelectedDayIndex")%>'/>
    <%
    Select Case cfGetDeviceTypeWithoutOS()
    Case G_CON_DEVICE_TABLET
    %>
        <table class="tbl_radius tbl_border" width="100%">
        <tr>
            <%
            For xIdx = -1 To 6
                If xIdx = -1 Then
                    '基点日前日
                    xClassHeaderDatePart = " past_BackgroundColor"
                Else
                    Select Case apWeekDayColorDivisionTable(0,xIdx)
                    Case 0  '平日
                        xClassHeaderDatePart = " sub_cell_header"
                    Case 1  '土曜日
                        xClassHeaderDatePart = " Saturday_BackgroundColor"
                    Case 2  '日祝日
                        xClassHeaderDatePart = " Holiday_BackgroundColor"
                    End Select
                    xClassHeaderDatePart = xClassHeaderDatePart & " clsDatePart"
                End If
                %>
                <td class="cell_center DateFont_Tablet <%=xClassHeaderDatePart%>">
                    <%=afConversionHeaderDate(xIdx)%>
                </td>
            <%Next%>
        </tr>
        </table>
<script type="text/javascript">
$(function () {
    
    //ヘッダ部日付押下時
    $(".clsDatePart").click(function () {
        //入力チェックNGの場合はイベントをキャンセルする
        if ($('#hidInputCheckNGFlag').val() == 'true') {
            return false;
        }
        
        if ($("#idSelectedDayIndex").val() != '') {
            //前回選択日付がある場合は選択中色を解除
            $('.clsDatePart').eq($("#idSelectedDayIndex").val()).removeClass('SelectedDay_BackgroundColor');
            $('.clsBumonHatchuryo_' + $("#idSelectedDayIndex").val()).removeClass('txtHatchuryoSelected');
        }
        //選択日付をセット
        $("#idSelectedDayIndex").val($(".clsDatePart").index(this));
        
        //選択中色を設定
        $(this).addClass('SelectedDay_BackgroundColor');
        $('.clsBumonHatchuryo_' + $("#idSelectedDayIndex").val()).addClass('txtHatchuryoSelected');
    });
})
</script>
    <%
    Case G_CON_DEVICE_SMARTPHONE
    %>
        <table width="100%">
            <tr>
                <td>
                    <button id='idDispPreviousDay' class="btnshiftdate"><</button>
                </td>
                <td class="cell_center" style='font-size:13;'>
                    <div style='color:White'><%=apNohimbiTokubetsuLabelChikan%></div>
                    <%For xIdx = 0 To 6
                        If xIdx = 0 Then
                            xClassDisp = ""
                        Else
                            xClassDisp = "nodisp"
                        End If

                        Select Case apWeekDayColorDivisionTable(0,xIdx)
                        Case 0  '平日
                            xClassHeaderDatePart = " Weekday_Color"
                        Case 1  '土曜日
                            xClassHeaderDatePart = " Saturday_Color"
                        Case 2  '日祝日
                            xClassHeaderDatePart = " Holiday_Color"
                        End Select
'                        xClassHeaderDatePart = xClassHeaderDatePart & " clsDatePart"
                        %>
                        <div>
                            <span id='idNohimbi_<%=xIdx%>' class="<%=xClassDisp%>" style='color:White'><%=Format(DateAdd("d",xIdx,Request("strKitembi")),"mm/dd")%><span class="<%=xClassHeaderDatePart%>"><%="(" & WeekdayName(Weekday(DateAdd("d",xIdx,Request("strKitembi"))),True) & ")"%></span></span>
                        </div>
                    <%Next%>
                </td>
                <td>
                    <button id='idDispNextDay' class="btnshiftdate">></button>
                </td>
            </tr>
        </table>
        
<script type="text/javascript">
$(function () {
    $("#idSelectedDayIndex").val(0);
    $("#idDispPreviousDay").attr('disabled', 'disabled');
    
    // 前日表示ボタン押下時処理
    $("#idDispPreviousDay").click(function () {
        asDispDate(-1);
    });
    
    // 翌日表示ボタン押下時処理
    $("#idDispNextDay").click(function () {
        asDispDate(1);
    });
})

function asDispDate(vDivision) {
    //入力チェックNGの場合はイベントをキャンセルする
    if ($('#hidInputCheckNGFlag').val() == 'true') {
        return false;
    }
    
    switch (vDivision) {
    case -1: //前日を表示
    case 1:  //翌日を表示
        //選択中の日付を非表示
        $("#idNohimbi_" + $("#idSelectedDayIndex").val()).hide();
        $(".clsTdHatchuZumiRyo_" + $("#idSelectedDayIndex").val()).hide();
        $(".clsTdHatchuRyo_" + $("#idSelectedDayIndex").val()).hide();
        break;
    case 0: //ページ遷移前の日付を表示
        //基点日の日付を非表示
        $("#idNohimbi_0").hide();
        $(".clsTdHatchuZumiRyo_0").hide();
        $(".clsTdHatchuRyo_0").hide();
        break;
    default:
        break;
    }
    
    //選択中日付インデックスを更新
    $("#idSelectedDayIndex").val(parseInt($("#idSelectedDayIndex").val()) + vDivision);
    
    //指定の日付を表示
    $("#idNohimbi_" + $("#idSelectedDayIndex").val()).show();
    $(".clsTdHatchuZumiRyo_" + $("#idSelectedDayIndex").val()).show();
    $(".clsTdHatchuRyo_" + $("#idSelectedDayIndex").val()).show();
    
    
    if ($("#idSelectedDayIndex").val() == 0) {
        //基点日を表示中は前日表示ボタンを無効化
        $("#idDispPreviousDay").attr('disabled', 'disabled');
    } else if ($("#idSelectedDayIndex").val() == 6) {
        //最終日を表示中は翌日表示ボタンを無効化
        $("#idDispNextDay").attr('disabled', 'disabled');
    } else {
        //前日表示ボタンを有効化
        $("#idDispPreviousDay").removeAttr("disabled");
        //翌日表示ボタンを有効化
        $("#idDispNextDay").removeAttr("disabled");
    } 
}
</script>
<%
    End Select
End Sub


'************************************************************************
'*  関数名      : asCreateHtml_IdxData
'*  機能概要    : オーダブック削除時のHIDDENを作成
'*  引数        : なし
'*  備考        : 
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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

<%
'************************************************************************
'*  関数名      : afCheckExistsBumon
'*  機能概要    : 部門存在チェック
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        : hidBumonCDExistFlg=1 の場合としたいが、部門存在している場合で部門存在フラグ = 0できているかもしれないので部門CD=0の時全てチェックを行う
'*              : PHP版では、リストが空の場合検索実行できない作りになっているので、移植の際は、この関数は不要。
'*  更新履歴    : Rev 18.9.19 【保守対応】部門DB側チェック追加(help-2478) by tamura
'************************************************************************
Function afCheckExistsBumon()
    Dim xSql
	Dim xParameterList
    Dim xResultCode

    afCheckExistsBumon = False
    
    Call csMonitorLog("meisai_ajax.asp", "afCheckExistsBumon")
    
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT TOP 1 'X' "
	xSql = xSql & " FROM M_部門 WITH(NOLOCK) "
	xSql = xSql & " WHERE 企業CD = ? "
	xSql = xSql & "   AND 店舗CD = ? "
	xSql = xSql & "   AND ISNULL(終了日付, '9999/99/99') >= ? "

	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)              '企業CD
	Call xParameterList.AddNumeric(Request("intTenpoCD"), 4, 0)            '店舗CD
	Call xParameterList.AddVarchar(cfRequestToCStr("strBumonKitembi"), 10) '部門基点日(月度開始日)
    
    Call csSQLMonitorLog("meisai_ajax.asp", "afCheckExistsBumon", xSql, xParameterList)
	
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afCheckExistsBumon(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
    Set xParameterList = Nothing
    Select Case xResultCode
    Case SQL_SUCCESS
    	'部門が存在するのに部門CD:0 で流れてきたパターン
    	Call csOutputLogTxt(err.number, "■部門チェック存在■afCheckExistsBumon(meisai_ajax.asp): Wk_ComCd=[" & Session("Wk_ComCd") & "] intTenpoCD=[" & Request("intTenpoCD") & "] intBumonCD=[" & Request("intBumonCD") & "] hidBumonCDExistFlg=[" & Request("hidBumonCDExistFlg") & "] strBumonKitembi=[" & Request("strBumonKitembi") & "] lngShiiresakiCD=[" & Request("lngShiiresakiCD") & "] intHatchuBunruiTempoGyotaiKubun=[" & Request("intHatchuBunruiTempoGyotaiKubun") & "] intHatchuBunruiCD=[" & Request("intHatchuBunruiCD") & "]", "Error", Request("strLogName"))
    	apProcessingResult = G_CON_RESULT_CODE_NG
    	Exit Function
    Case SQL_DATA_NONE
    	'OK    
    Case Else
        'SQL_NG
        apProcessingResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Exit Function
    End Select

	afCheckExistsBumon = True
	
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
'*              : ・thf020\meisai_ajax.asp
'*              : ・thf110\meisai_ajax.asp ※このファイル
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
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
        
        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ajax.asp)", Request("strLogName"), apblnConst_DebugMode)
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
%>
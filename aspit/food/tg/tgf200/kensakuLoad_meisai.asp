
<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tgf200/include_ajax.asp"-->
<!--#INCLUDE FILE="../tgf200/kensakuLoad_meisai_html_pc.asp"-->
<!--#INCLUDE FILE="../tgf200/kensakuLoad_meisai_html_smartp.asp"-->
<!--#INCLUDE FILE="../tgf200/kensakuLoad_meisai_html_tablet.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_tenposhokuzai.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.8.11  検索実行にてタイムアウトになる不具合対応 by 高木
'*              :              発注分類登録がない食材で棚卸実施日に実棚があるのみの場合に画面に表示されないバグを修正 by 高木
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応・取扱終了分表示対応 by 吉村
'*              : Rev 15.11.30 検索実行にてタイムアウトになる不具合対応(afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch) by tamura
'*              : Rev 15.12.3  検索実行にてタイムアウトになる不具合対応(検索実行時 G_振替Fにインデックスを指定) by tamura
'*              : Rev 16.2.3   操作監視履歴作成処理を追加 by 田坂
'*              : Rev 16.2.3   タイムアウトエラー対応でSQLの分割を実施 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)、tempテーブル使用追加、ワーク事前削除コメントアウト化対応 by tamura
'*              : Rev 16.2.8   タイムアウトエラー対応で最初のINSERTに一時テーブル利用 by 吉村
'*              : Rev 16.2.29  棚卸後振替入庫数量に正しく値が入らないバグ対応 by tamura
'*              :              大分類/中分類順指定時の表示順修正 by 土井
'*              : Rev 16.3.9   在庫取扱中かどうかの判断の不具合修正（取扱終了日は取扱中に含む） 
'*                             部門セレクトから値が渡ってこなかった場合の対策    by 森川
'*              : Rev 16.3.28  大分類、中分類ヘッダ表示対応 by 末永
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev.17.3.3   検索実行時タイムアウトエラー対応 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.7.9   No.19_011 棚卸入力Ｗボタン仕様の件(s-932) 
'*              :              No.19_014 棚棚卸入力Ｗボタン「部門＝未設定」時の仕様の件(s-963) by tamura
'*              : Rev 19.8.5   検索実行時の件数取得不具合修正(help-4016) by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.12.16 【保守対応】No.315 棚卸入力タイムアウト対応（help-7219） by tamura
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 22.3.24  No.318 レスポンス向上対応（s-1144） by tamura
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'*              : Rev 23.2.20   V2A9-104 食材マスタ自動削除プログラム構築 削除予定食材を非表示とする by 川上
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                    = apRequestDataMap.GetStr("strLogName")
    apintDisplayCount               = apRequestDataMap.GetInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    apblnShowSupportButton          = apRequestDataMap.GetBool("blnShowSupportButton")
    apblnShowTanaSummaryInfo        = apRequestDataMap.GetBool("blnShowTanaSummaryInfo")
    apintSortOrder                  = apRequestDataMap.GetInt("intSortOrder", P_CON_SORT_ORDER_SHOKUZAI_CODE)
    apintShowShokuzaiCode           = apRequestDataMap.GetInt("intShowShokuzaiCode", P_CON_SHOW_SHOKUZAI_CODE_SHOW)
    apdateTanaoroshiDate            = apRequestDataMap.GetStr("dateTanaoroshiDate")
    apstrTanaoroshiGatsudo          = apRequestDataMap.GetStr("strTanaoroshiGatsudo")
    aplngKigyo                      = apRequestDataMap.GetLng("lngKigyo", 0)
    apintTenpo                      = apRequestDataMap.GetInt("intTenpo", 0)
    apintBumon                      = apRequestDataMap.GetInt("intBumon", 0)
    aplngHacchuBunrui               = apRequestDataMap.GetLng("lngHacchuBunrui", 0)
    apintSyokuzaiDaiBunrui          = apRequestDataMap.GetInt("intDaiBunrui", 0)
    apintSyokuzaiChuBunrui          = apRequestDataMap.GetInt("intChuBunrui", 0)
    apstrKigyoShokuzaiCodeFrom      = apRequestDataMap.GetStr("strKigyoShokuzaiCodeFrom")
    apstrKigyoShokuzaiCodeTo        = apRequestDataMap.GetStr("strKigyoShokuzaiCodeTo")
    apstrKigyoShokuzaiCode          = apRequestDataMap.GetStr("strKigyoShokuzaiCode")
    apintKigyoShokuzaiCodeMethod    = apRequestDataMap.GetInt("intKigyoShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrKigyoShokuzaiName          = apRequestDataMap.GetStr("strKigyoShokuzaiName")
    apintHanseihinKubun             = apRequestDataMap.GetInt("intHanseihinKubun", P_CON_HANSEIHIN_KUBUN_ALL)
    apintIncludeKeihiKamokuShokuzai = apRequestDataMap.GetInt("intIncludeKeihiKamokuShokuzai", P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE)
    apintTanaoroshiInputStatus      = apRequestDataMap.GetInt("intTanaoroshiInputStatus", P_CON_TANAOROSHI_INPUT_STATUS_ALL)
    apblnShowOnlyZaikoPositive      = apRequestDataMap.GetBool("blnShowOnlyZaikoPositive")
    apblnFilterNoUseShokuzai        = apRequestDataMap.GetBool("blnFilterNoUseShokuzai")
    apintMonthOfNoUseForFilter      = apRequestDataMap.GetInt("intMonthOfNoUseForFilter", 1)
    apblnExistBumon             = apRequestDataMap.GetBool("blnExistBumon")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode", G_CON_FC_MODE_NORMAL)
    apintKessanDay              = apRequestDataMap.GetInt("intKessanDay", 99)
    apintGatsudoFlg             = apRequestDataMap.GetInt("intGatsudoFlg", 0)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStr("strExeKickDateTime")
    apintCurrentPage            = apRequestDataMap.GetInt("intCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    apdateZenTanaoroshiDate     = apRequestDataMap.GetStr("dateZenTanaoroshiDate")
    apblnExistsDiscontinued     = apRequestDataMap.GetBool("blnExistsDiscontinued")
    If apstrSourceId = "" And aplngHacchuBunrui = 0 Then
        apblnShowOnlyZaikoPositive = False
        apblnFilterNoUseShokuzai = False
    End If
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL    
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If

    If apstrSourceId = "" Then
        '操作監視履歴作成処理（開始）
        Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        Call csCollectOperationLog("検索実行")
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_MeisaiSearch()
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(apintResultCode) %>" />
<input type="hidden" id="hidShimeShoriYM" value="<% cwStr(apstrShimeShoriYM) %>" />
<%
    End If

    '操作監視履歴作成処理（終了）
    Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)

    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase

    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応・取扱終了分表示対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でワーク事前削除コメントアウト化対応 by tamura
'*              : Rev 16.3.9   部門セレクトから値が渡ってこなかった場合の対策    by 森川
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.7.9   No.19_014 棚棚卸入力Ｗボタン「部門＝未設定」時の仕様の件(s-963) by tamura
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'************************************************************************
    Dim xblnValid
    Dim xTemp
    
    '[M_在庫ｺﾝﾄﾛｰﾙ]情報を取得
    If Not afGetZaikoCtl(aplngKigyo, apobjZaikoCtl) Then
        Exit Sub
    End If
    If aplngKigyo = 0 Then
        aplngKigyo = apobjZaikoCtl.lngKigyo
    End If
    If apblnIsTenpo Then
        apintTenpoCd = apintLogonTenpoCd
    Else
        '店舗INDEX→店舗CD
        apintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngKigyo, apintTenpo, apblnConst_DebugMode)
        Call csOutputLogDebug("asMain_MeisaiSearch(kensakuLoad_meisai.asp)", "apintTenpo=" & apintTenpo, apblnConst_DebugMode)
        Call csOutputLogDebug("asMain_MeisaiSearch(kensakuLoad_meisai.asp)", "apintTenpoCd=" & apintTenpoCd, apblnConst_DebugMode)
    End If
    '部門特定しているか判定
    If apintBumon = 0 Then
        If apstrSourceId = "" Then
            '選択店舗に部門が存在するのに部門CDが0で渡ってきた場合は部門セレクトのエラーと判断する（検索ボタン押下時のみ）
            If Not afConfirmBumonIsSelected(aplngKigyo, apintTenpoCd) Then
                Exit Sub
            End If
        End If
        apblnBumonIsSelected = True
    ElseIf apintBumon = -1 Then
        apintBumon = 0
    Else
        apblnBumonIsSelected = True
    End If

    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' 在庫締処理中か否かをチェック
        '--------------------------------------------------------
        If Not afGetZaikoShimeShoriChuGatsudo(aplngKigyo, apstrShimeShoriYM) Then
            Exit Sub
        End If
        If apstrShimeShoriYM <> "" Then
            apintResultCode = P_CON_RESULT_CODE_ZAIKO_SHIME_WORK_IN_PROCESSING
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' データ不整合入力チェック
        '--------------------------------------------------------
        Select Case apobjZaikoCtl.intBunruiBetsuTanaKubun
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI
            '食材単位
            If Not afValidateExistHacchuBunruiTanaoroshi(xblnValid) Then
                apintResultCode = cfIIf(apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL, G_CON_RESULT_CODE_NG, apintResultCode)
                Exit Sub
            End If
            If Not (xblnValid) Then
                apintResultCode = P_CON_RESULT_CODE_EXIST_HACCHU_BUNRUI_TANAOROSHI
                Exit Sub
            End If
        Case P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI
            '発注分類単位
            If Not afValidateExistShokuzaiTanaoroshi(xblnValid) Then
                apintResultCode = cfIIf(apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL, G_CON_RESULT_CODE_NG, apintResultCode)
                Exit Sub
            End If
            If Not (xblnValid) Then
                apintResultCode = P_CON_RESULT_CODE_EXIST_SHOKUZAI_TANAOROSHI
                Exit Sub
            End If
        End Select
        
        '--------------------------------------------------------
        ' いろいろと算出
        '--------------------------------------------------------
        '[M_発注ｺﾝﾄﾛｰﾙ]情報を取得
        If Not afGetHacchuControl(aplngKigyo, apobjHacchuControl) Then
            Exit Sub
        End If
        '・締年月の月度終了日・発注分類使用期間を取得
        Call csGetGetudoDate(apobjZaikoCtl.strShimeYM, apintKessanDay, apintGatsudoFlg, apdateHacchuBunruiUseDateFrom, apstrShimeEndDate)
        Call csGetGetudoDate(apobjZaikoCtl.strShimeYMNext2, apintKessanDay, apintGatsudoFlg, xTemp, apdateHacchuBunruiUseDateTo)
        '・棚卸実施日の月末判定
        apblnIsEndDate = afIsEndDate()
        '・棚卸実施月度の取得
        Call csGetGetudo(apdateTanaoroshiDate, apintKessanDay, apintGatsudoFlg, apstrTanaoroshiGatsudo)
        '・前回棚卸日の算出
        If Not afGetZenTanaoroshiDate(apdateZenTanaoroshiDate) Then
            Exit Sub
        End If
        If apstrTanaoroshiGatsudo <= apobjZaikoCtl.strShimeYM Then
            '棚卸入力状況別表示区分を入力済み食材を表示に固定
            apintTanaoroshiInputStatus = P_CON_TANAOROSHI_INPUT_STATUS_INPUT
        End If
        If apblnConst_DebugMode Then
            Call csOutputLogTxt(Err.Number, "asMain_MeisaiSearch(kensakuLoad_meisai.asp):" & Err.Description & "【apstrShimeEndDate】" & apstrShimeEndDate, "Debug", apstrLogName)
            Call csOutputLogTxt(Err.Number, "asMain_MeisaiSearch(kensakuLoad_meisai.asp):" & Err.Description & "【apblnIsEndDate】" & apblnIsEndDate, "Debug", apstrLogName)
            Call csOutputLogTxt(Err.Number, "asMain_MeisaiSearch(kensakuLoad_meisai.asp):" & Err.Description & "【apdateTanaoroshiDate】" & apdateTanaoroshiDate, "Debug", apstrLogName)
            Call csOutputLogTxt(Err.Number, "asMain_MeisaiSearch(kensakuLoad_meisai.asp):" & Err.Description & "【apstrTanaoroshiGatsudo】" & apstrTanaoroshiGatsudo, "Debug", apstrLogName)
            Call csOutputLogTxt(Err.Number, "asMain_MeisaiSearch(kensakuLoad_meisai.asp):" & Err.Description & "【apdateZenTanaoroshiDate】" & apdateZenTanaoroshiDate, "Debug", apstrLogName)
        End If
        
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
'        If Not afDeleteWork_MeisaiSearch() Then
'            Exit Sub
'        End If
        
        '--------------------------------------------------------
        ' 対象食材をワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 中間ワークテーブル（単位別レコード）を作成
        '--------------------------------------------------------
        If Not afInsertWGChukanTanaoroshi_MeisaiSearch() Then
            Exit Sub
        End If

        '--------------------------------------------------------
        ' 中間ワークテーブルの出力用の単価と金額を更新
        '--------------------------------------------------------
        If Not afUpdateWork_OutputPrice() Then
            Exit Sub
        End If
        
        If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
            '--------------------------------------------------------
            ' 中間ワークテーブルからワークテーブルへ数量をまとめる
            '--------------------------------------------------------
            If Not afUpdateWorkFromWGChukanTanaoroshi_MeisaiSearch(True) Then
                Exit Sub
            End If
        End If
        
        If apstrTanaoroshiGatsudo > apobjZaikoCtl.strShimeYM Then
            '--------------------------------------------------------
            ' フラグのUPDATE
            '--------------------------------------------------------
            If Not afInsertWork_UpdateFlags_MeisaiSearch() Then
                Exit Sub
            End If
        End If
    Else
        '--------------------------------------------------------
        ' 画面の内容をワークテーブルに反映
        '--------------------------------------------------------
        If Not afUpdateWork_Input() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 画面指定に応じてワークテーブルの行番号を更新
    '--------------------------------------------------------
    If apstrSourceId = "" Or _
       apstrSourceId = "imgFilterByWarning_MeisaiSearch" Or _
       apstrSourceId = "imgFilterByError_MeisaiSearch" Or _
       apstrSourceId = "imgFilterByAll_MeisaiSearch" Or _
       apstrSourceId = "imgFilterByDiscon_MeisaiSearch" Then
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    apblnIsReadOnly = (apstrTanaoroshiGatsudo <= apobjZaikoCtl.strShimeYM)
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        apintResultCode = G_CON_RESULT_CODE_NO_DATA
    End If
    
    '--------------------------------------------------------
    ' 作業中ユーザ有無のチェック
    '--------------------------------------------------------
    If apintResultCode <> G_CON_RESULT_CODE_NO_DATA Then
        If Not IsEmpty(apstrSourceId) then  'ページ遷移などの場合
            If Not afUpdateEditFlagInitialize() Then
                Exit Sub
            End If      
        End If
        If Not afCheckOtherSession() Then
            Exit Sub
        End If      
    End If

End Sub

Function afCheckOtherSession()
'************************************************************************
'*  関数名      : Function afCheckOtherSession
'*  機能概要    : 重複レコード入力中のチェックと更新制御
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 22.3.24  No.318 レスポンス向上対応（s-1144） by tamura
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount

    afCheckOtherSession = False
    Set xParameterList = New ParameterList

    '作業中食材をチェック(あれば更新不可のレコードにする)
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015]"
    xSql = xSql & "   SET 棚卸入力更新可否フラグ = 0"
    xSql = xSql & "  FROM [WG_棚卸入力2015] AS MY"
    xSql = xSql & " WHERE MY.[作成日時]   = ?"
    xSql = xSql & "   AND MY.[AspitID]  = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60))
    xSql = xSql & "   AND EXISTS"
    xSql = xSql & "      (SELECT *"
    xSql = xSql & "         FROM [WG_棚卸入力2015] AS OTHER WITH(NOLOCK)"
    xSql = xSql & "        WHERE OTHER.[作成日時]               > dateadd(MINUTE, " & -P_CON_TIME_RANGE_MINUTES & ", MY.[作成日時])"
    xSql = xSql & "          AND OTHER.[AspitID]                <> MY.[AspitID]"
    xSql = xSql & "          AND OTHER.[企業CD]                 = MY.[企業CD]"
    xSql = xSql & "          AND OTHER.[店舗CD]                 = MY.[店舗CD]"
    xSql = xSql & "          AND OTHER.[部門CD]                 = MY.[部門CD]"
    xSql = xSql & "          AND OTHER.[年月日]                 = MY.[年月日]"
    xSql = xSql & "          AND OTHER.[企業食材CD]             = MY.[企業食材CD]"
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        xSql = xSql & "      AND OTHER.[発注分類CD]             = MY.[発注分類CD]"
    End If
    xSql = xSql & "          AND OTHER.[棚卸入力更新可否フラグ] = 1 "
    xSql = xSql & "      )"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afCheckOtherSession(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        If xRcdCount <> 0 Then
            If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI Then
                apstrEditCautioin = P_CON_MSG_EDITCAUTION_01
            ElseIf apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
                apstrEditCautioin = P_CON_MSG_EDITCAUTION_02
            End If
        Else
            apstrEditCautioin = ""
        End If
        afCheckOtherSession = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afUpdateEditFlagInitialize()
'************************************************************************
'*  関数名      : Function afUpdateEditFlagInitialize
'*  機能概要    : [WG_棚卸入力2015]のOn更新
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount

    afUpdateEditFlagInitialize = False
    Set xParameterList = New ParameterList

    'ページ遷移時などの場合、更新可に初期化(裏で更新されているレコードは更新不可のまま)
    xSql = ""
    xSql = xSql & "  UPDATE [WG_棚卸入力2015] "
    xSql = xSql & "  SET 棚卸入力更新可否フラグ = 1"
    xSql = xSql & "  FROM [WG_棚卸入力2015] AS MY"
    xSql = xSql & " WHERE MY.[作成日時]   = ?"
    xSql = xSql & "   AND MY.[AspitID]  = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & "   AND EXISTS"
    xSql = xSql & "      (SELECT *"
    xSql = xSql & "         FROM [WG_棚卸入力2015] AS OTHER"
    xSql = xSql & "        WHERE OTHER.[作成日時]               > dateadd(MINUTE, " & -P_CON_TIME_RANGE_MINUTES & ", MY.[作成日時])"
    xSql = xSql & "          AND OTHER.[企業CD]                 = MY.[企業CD]"
    xSql = xSql & "          AND OTHER.[店舗CD]                 = MY.[店舗CD]"
    xSql = xSql & "          AND OTHER.[部門CD]                 = MY.[部門CD]"
    xSql = xSql & "          AND OTHER.[年月日]                 = MY.[年月日]"
    xSql = xSql & "          AND OTHER.[企業食材CD]             = MY.[企業食材CD]"
    xSql = xSql & "          AND (   OTHER.[棚卸入力更新可否フラグ] = 1"
    xSql = xSql & "               OR OTHER.[更新要否フラグ] = 0)"
    xSql = xSql & "      )"
    xSql = xSql & "   AND MY.[棚卸入力更新可否フラグ] = 0"

    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateEditFlagInitialize(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    afUpdateEditFlagInitialize = True
End Function


Function afConfirmBumonIsSelected(ByVal vlngKigyoCd, ByVal vintTenpoCd)
'************************************************************************
'*  関数名      : Function afConfirmBumonIsSelected
'*  機能概要    : 選択企業店舗に部門が存在するかを取得
'*  引数        : ByVal vlngKigyoCd        : 企業CD
'*              : ByVal vintTenpoCd        : 店舗CD
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 16.3.9   部門セレクトから値が渡ってこなかった場合の対策 新規作成  by 森川
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xstrBumonKitenDate
    Dim xTemp
    
    afConfirmBumonIsSelected = False

    '部門基点日の算出
    Call csGetGetudoDate(apobjZaikoCtl.strShimeYM, apintKessanDay, apintGatsudoFlg, xstrBumonKitenDate, xTemp)
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_部門]"
    xSql = xSql & " WHERE [M_部門].[企業CD] = ?"
    xSql = xSql & " AND [M_部門].[店舗CD] = ?"
    xSql = xSql & " AND [M_部門].[終了日付] >= ?"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(vintTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(xstrBumonKitenDate, 10)  '終了日付…Varchar(10)

    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afConfirmBumonIsSelected(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '部門が存在するのに部門CDが0で渡ってきた場合は部門リストのエラーと判断する
        Call csOutputSqlLogError_Param("afConfirmBumonIsSelected(kensakuLoad_meisai.asp):部門が選択されていません。", xSql, xParameterList)
        apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
    Case SQL_DATA_NONE
        '部門が存在しない場合は、部門特定されていると判断する
        afConfirmBumonIsSelected = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select


End Function

Function afGetZaikoShimeShoriChuGatsudo(ByVal vlngKigyoCd, ByRef rZaikoShimeShoriChuGatsudo)
'************************************************************************
'*  関数名      : Function afGetZaikoShimeShoriChuGatsudo
'*  機能概要    : 在庫締処理中の月度を取得
'*  引数        : ByVal vlngKigyoCd                : 企業CD
'*              : ByRef rZaikoShimeShoriChuGatsudo : 在庫締処理中月度(yyyy/mm)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : False時のapintResultCode
'*              : G_CON_RESULT_CODE_NG_RETRY_POSSIBLE:異常時（リトライ可能）
'*              : G_CON_RESULT_CODE_NG               :異常時
'*  更新履歴    : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新規作成 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetZaikoShimeShoriChuGatsudo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " MAX([G_在庫締管理F].[締年月]) AS 月度"
    xSql = xSql & " FROM [G_在庫締管理F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_在庫締管理F].[企業CD] = ?"
    xSql = xSql & " AND [G_在庫締管理F].[処理ｽﾃｰﾀｽ] = 1"
    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rZaikoShimeShoriChuGatsudo, "afGetZaikoShimeShoriChuGatsudo(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetZaikoShimeShoriChuGatsudo = True
    Case SQL_DATA_NONE
        afGetZaikoShimeShoriChuGatsudo = True
        rZaikoShimeShoriChuGatsudo = ""
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afValidateExistHacchuBunruiTanaoroshi(ByRef rblnValid)
'************************************************************************
'*  関数名      : Function afValidateExistHacchuBunruiTanaoroshi
'*  機能概要    : 発注分類単位での入力実績有無チェック
'*  引数        : ByRef rblnValid : 発注分類単位での入力実績なしの場合True
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afValidateExistHacchuBunruiTanaoroshi = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_棚卸F].[企業CD] = ?"
    xSql = xSql & " AND [G_棚卸F].[年月日] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10)
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [G_中間分類棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_中間分類棚卸F].[企業CD] = [G_棚卸F].[企業CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[店舗CD] = [G_棚卸F].[店舗CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[部門CD] = [G_棚卸F].[部門CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[年月日] = [G_棚卸F].[年月日]"
    xSql = xSql & " AND [G_中間分類棚卸F].[企業食材CD] = [G_棚卸F].[企業食材CD]"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistHacchuBunruiTanaoroshi(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rblnValid = False
        afValidateExistHacchuBunruiTanaoroshi = True
    Case SQL_DATA_NONE
        rblnValid = True
        afValidateExistHacchuBunruiTanaoroshi = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afValidateExistShokuzaiTanaoroshi(ByRef rblnValid)
'************************************************************************
'*  関数名      : Function afValidateExistShokuzaiTanaoroshi
'*  機能概要    : 食材単位での入力実績有無チェック
'*  引数        : ByRef rblnValid : 食材単位での入力実績なしの場合True
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afValidateExistShokuzaiTanaoroshi = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_棚卸F].[企業CD] = ?"
    xSql = xSql & " AND [G_棚卸F].[年月日] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10)
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [G_中間分類棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_中間分類棚卸F].[企業CD] = [G_棚卸F].[企業CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[店舗CD] = [G_棚卸F].[店舗CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[部門CD] = [G_棚卸F].[部門CD]"
    xSql = xSql & " AND [G_中間分類棚卸F].[年月日] = [G_棚卸F].[年月日]"
    xSql = xSql & " AND [G_中間分類棚卸F].[企業食材CD] = [G_棚卸F].[企業食材CD]"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistShokuzaiTanaoroshi(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        rblnValid = False
        afValidateExistShokuzaiTanaoroshi = True
    Case SQL_DATA_NONE
        rblnValid = True
        afValidateExistShokuzaiTanaoroshi = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afIsEndDate()
'************************************************************************
'*  関数名      : Function afIsEndDate
'*  機能概要    : 棚卸日の月末判定
'*  引数        : 無し
'*  戻り値      : True:月度末日として扱う場合、False:月度末日として扱わない場合
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    Select Case apobjZaikoCtl.intMonthEndTanaKubun
    Case P_CON_MONTH_END_TANA_KUBUN_NONE
        '実施しない
        afIsEndDate = False
    Case P_CON_MONTH_END_TANA_KUBUN_EXEC
        '実施する
        afIsEndDate = False
        If apintKessanDay = 99 Then
            If Day(apdateTanaoroshiDate) = cfGetDaysInMonth(apdateTanaoroshiDate) Then
                afIsEndDate = True
            End If
        Else
            If Day(apdateTanaoroshiDate) = apintKessanDay Then
                afIsEndDate = True
            End If
        End If
    Case P_CON_MONTH_END_TANA_KUBUN_EXEC_END_ONLY
        '月末のみ実施する
        afIsEndDate = True
    End Select
End Function

Function afGetZenTanaoroshiDate(ByRef rdateZenTanaoroshiDate)
'************************************************************************
'*  関数名      : Function afGetZenTanaoroshiDate
'*  機能概要    : 前回棚卸日の取得処理
'*  引数        : ByRef rdateZenTanaoroshiDate : 前回棚卸日(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 19.7.9   No.19_011 棚卸入力Ｗボタン仕様の件(s-932) by tamura
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xstrTmpGatsudo
    Dim xTemp
    
    afGetZenTanaoroshiDate = False
    
    If apblnIsEndDate Then
        '月度末の場合前月度終了日
        xstrTmpGatsudo = Left(cfFormatDateYMD(DateAdd("m", -1, apstrTanaoroshiGatsudo & "/01")), 7)
        Call csGetGetudoDate(xstrTmpGatsudo, apintKessanDay, apintGatsudoFlg, xTemp, rdateZenTanaoroshiDate)
        afGetZenTanaoroshiDate = True
        Exit Function
    End If
    
    '前回を検索
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " ISNULL(MAX([G_棚卸F].[年月日]),'') AS 前回棚卸日"
    xSql = xSql & " FROM [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_棚卸F].[企業CD] = ?"
    xSql = xSql & " AND [G_棚卸F].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
        xSql = xSql & " AND [G_棚卸F].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
    xSql = xSql & " AND [G_棚卸F].[年月日] < ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rdateZenTanaoroshiDate, "afGetZenTanaoroshiDate(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetZenTanaoroshiDate = True
    Case SQL_DATA_NONE
        rdateZenTanaoroshiDate = ""
        afGetZenTanaoroshiDate = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetZenTanaoroshiDate = True
    
End Function


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WG_棚卸入力2015] "
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afDeleteWork_MeisaiSearch = True
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    
    afInsertWork_MeisaiSearch = False
    
    '対象食材のINSERT
    If Not afInsertWork_InsertShokuzai_MeisaiSearch() Then
        Exit Function
    End If
    
    If apstrTanaoroshiGatsudo > apobjZaikoCtl.strShimeYM Then
        '半製品のマスタ単価UPDATE
        If Not afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch() Then
            Exit Function
        End If
        
        'マスタ単価を適用しないケース向けの単価UPDATE
        If Not afInsertWork_UpdateTanka_MeisaiSearch() Then
            Exit Function
        End If
    End If
    
    'ワークテーブルの棚卸後入庫数、棚卸後出庫数の導出項目UPDATE
    If Not afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch() Then
        Exit Function
    End If
    
    'ワークテーブルの理論在庫数の導出項目UPDATE
    '・振替出庫数のUPDATE
    If Not afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch() Then
        Exit Function
    End If
    '・振替入庫数のUPDATE
    If Not afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch() Then
        Exit Function
    End If
    '・仕入入庫数のUPDATE
    If Not afInsertWork_UpdateShiireAmount_MeisaiSearch() Then
        Exit Function
    End If
    '・廃棄出庫数のUPDATE
    If Not afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch() Then
        Exit Function
    End If
    '・出庫数のUPDATE
    If Not afInsertWork_UpdateShukkoAmount_MeisaiSearch() Then
        Exit Function
    End If
    '・生産入庫数のUPDATE
    If Not afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch() Then
        Exit Function
    End If
    
    afInsertWork_MeisaiSearch = True
    
End Function


Function afInsertWork_InsertShokuzai_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_InsertShokuzai_MeisaiSearch
'*  機能概要    : 対象食材をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.3   タイムアウトエラー対応でSQLの分割を実施 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.2.8   タイムアウトエラー対応で最初のINSERTに一時テーブル利用 by 吉村
'*              : Rev 16.3.9   在庫取扱中かどうかの判断の不具合修正（取扱終了日は取扱中に含む） by 森川
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev.17.3.3   検索実行時タイムアウトエラー対応 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.8.5   検索実行時の件数取得不具合修正(help-4016) by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 21.12.16 【保守対応】No.315 棚卸入力タイムアウト対応（help-7219） by tamura
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'*              : Rev 23.2.20   V2A9-104 食材マスタ自動削除プログラム構築 削除予定食材を非表示とする by 川上
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xObjArgument
    Dim xRcdCount
    Dim xstrBeginYM
    Dim xArray
    Dim xIdx
    
    afInsertWork_InsertShokuzai_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文(条件緩めにまずは一時テーブルにINSERT)
    xSql = ""
    xSql = xSql & "SELECT * INTO #temp_tgf200_Work FROM "
    xSql = xSql & "(SELECT 企業CD"
    xSql = xSql & ", 店舗CD"
    xSql = xSql & ", 企業食材CD"
    xSql = xSql & ", 企業食材名称"
    xSql = xSql & ", 規格"
    xSql = xSql & ", 大分類CD"
    xSql = xSql & ", 中分類CD"
    xSql = xSql & ", 仕入先CD"
    xSql = xSql & ", 業者食材CD"
    xSql = xSql & ", 取扱終了日_在庫"
    xSql = xSql & ", 半製品区分"
    xSql = xSql & ", 配送部門CD"
    xSql = xSql & ", 配送区分"
    xSql = xSql & ", 本部在庫単位"
    xSql = xSql & ", 単価単位"
    xSql = xSql & ", 新半製品開始日"
    xSql = xSql & ", 新半製品原価"
    xSql = xSql & ", 新振替単価開始日"
    xSql = xSql & ", 新振替単価適用区分"
    xSql = xSql & ", 新振替単価"
    xSql = xSql & ", 振替単価"
    xSql = xSql & ", 半製品原価"
    xSql = xSql & ", 振替単価適用区分"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai 
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    '売価情報は後で更新
    xObjArgument.Select_BaikaItem = False
    xSql = xSql & " FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " WHERE 店舗使用食材.[開始日] <= ?"
    xSql = xSql & " AND 店舗使用食材.[終了日] > ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '開始日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '終了日:Varchar(10) ※棚卸実施日
    '削除予定食材は除外
    xSql = xSql & " AND 店舗使用食材.[削除予定日付] = '9999/99/99'"
    '検索条件：企業
    xSql = xSql & " AND 店舗使用食材.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    '検索条件：店舗
    xSql = xSql & " AND 店舗使用食材.[店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    '検索条件：食材大分類
    If apintSyokuzaiDaiBunrui > 0 Then
        xSql = xSql & " AND 店舗使用食材.[大分類CD] = ?"
        Call xParameterList.AddNumeric(apintSyokuzaiDaiBunrui, 4, 0)    '大分類CD:Numeric(4, 0)
    End If
    '検索条件：食材中分類
    If apintSyokuzaiChuBunrui > 0 Then
        xSql = xSql & " AND 店舗使用食材.[中分類CD] = ?"
        Call xParameterList.AddNumeric(apintSyokuzaiChuBunrui, 4, 0)    '中分類CD:Numeric(4, 0)
    End If
    '検索条件：企業食材コード
    Select Case apintKigyoShokuzaiCodeMethod
    Case G_CON_SHITEI_METHOD_VALUE
        If apstrKigyoShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] = ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)      '企業食材CD:Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
        If apstrKigyoShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND CONVERT(Varchar, 店舗使用食材.[企業食材CD]) LIKE ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom & "%", 14)'企業食材CD:Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_RANGE
        If apstrKigyoShokuzaiCodeFrom <> "" Then
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] >= ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeFrom, 13)      '企業食材CD:Varchar(13)
        End If
        If apstrKigyoShokuzaiCodeTo <> "" Then
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] <= ?"
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCodeTo, 13)        '企業食材CD:Varchar(13)
        End If
    Case G_CON_SHITEI_METHOD_MULTIPLE
        If apstrKigyoShokuzaiCode <> "" Then
            Call csOutputLogDebug("afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", "apstrKigyoShokuzaiCode=" & apstrKigyoShokuzaiCode, apblnConst_DebugMode)
            xArray = Split(apstrKigyoShokuzaiCode, vbLf)
            xSql = xSql & " AND 店舗使用食材.[企業食材CD] IN ("
            For xIdx = 0 To UBound(xArray)
                If xIdx > 0 Then
                    xSql = xSql & ", ?"
                Else
                    xSql = xSql & "?"
                End If
                Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 13)          '企業食材CD:Varchar(13)
            Next
            xSql = xSql & ")"
        End If
    End Select
    '検索条件：企業食材名称
    If apstrKigyoShokuzaiName <> "" Then
        xSql = xSql & " AND (店舗使用食材.[企業食材名称] LIKE ? OR 店舗使用食材.[企業食材ｶﾅ名称] LIKE ?)"
        Call xParameterList.AddVarchar("%" & apstrKigyoShokuzaiName & "%", 52)  '企業食材名称:Varchar(50)
        Call xParameterList.AddVarchar("%" & apstrKigyoShokuzaiName & "%", 52)  '企業食材ｶﾅ名称:Varchar(50)
    End If
    '検索条件：半製品区分
    Select Case apintHanseihinKubun
    Case P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY
        xSql = xSql & " AND (    店舗使用食材.[半製品区分] = 0"
        xSql = xSql & "      OR (    店舗使用食材.[半製品区分] = 1"
        xSql = xSql & "          AND 店舗使用食材.[ロス管理対象区分] <> 0"
        xSql = xSql & "          AND (店舗使用食材.[配送区分] <> 0 OR 店舗使用食材.[配送部門CD] <> 0)"
        xSql = xSql & "         ) "
        xSql = xSql & "     ) "
    Case P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY
        xSql = xSql & " AND 店舗使用食材.[半製品区分] = 1"
        xSql = xSql & " AND 店舗使用食材.[ロス管理対象区分] <> 0"
        xSql = xSql & " AND 店舗使用食材.[配送区分] = 0"
        xSql = xSql & " AND 店舗使用食材.[配送部門CD] = 0"
    Case P_CON_HANSEIHIN_KUBUN_ALL
        xSql = xSql & " AND (店舗使用食材.[半製品区分] = 0 OR 店舗使用食材.[ロス管理対象区分] <> 0)"
    End Select
    xSql = xSql & ") AS TMP_TABLE"
    xSql = xSql & ";"
    
    'SQL文(一時テーブルから[WG_棚卸入力2015]へINSERT)
    xSql = xSql & "INSERT INTO [WG_棚卸入力2015] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[半製品区分]"
    xSql = xSql & ",[企業食材名称]"
    xSql = xSql & ",[規格]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部門CD]"
    xSql = xSql & ",[年月日]"
    xSql = xSql & ",[発注分類CD]"
    xSql = xSql & ",[登録区分]"
    xSql = xSql & ",[優先順位]"
    xSql = xSql & ",[大分類CD]"
    xSql = xSql & ",[中分類CD]"
    xSql = xSql & ",[仕入先CD]"
    xSql = xSql & ",[配送部門CD]"
    xSql = xSql & ",[業者食材CD]"
    xSql = xSql & ",[在庫取扱終了日]"
    xSql = xSql & ",[単位CD]"
    xSql = xSql & ",[単位名称]"
    xSql = xSql & ",[本部単価]"
    xSql = xSql & ",[棚卸単価]"
    xSql = xSql & ",[棚卸数]"
    xSql = xSql & ",[検索時棚卸金額]"
    xSql = xSql & ",[直近棚卸日]"
    xSql = xSql & ",[直近棚卸数]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & " ? AS [作成日時]"
    xSql = xSql & ",? AS [AspitID]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & ",食材情報.[企業CD]"
    xSql = xSql & ",食材情報.[企業食材CD]"
    xSql = xSql & ",食材情報.[半製品区分]"
    xSql = xSql & ",食材情報.[企業食材名称]"
    xSql = xSql & ",食材情報.規格"
    xSql = xSql & ",食材情報.[店舗CD]"
    xSql = xSql & ",食材情報.[部門CD]"
    xSql = xSql & ",? AS [年月日]"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    '★発注分類関連項目についてメモ
    '・ワークの[発注分類CD]はソート用と有無マークで、NULLか非NULLしか参照されない（※発注分類指定時といずれかの発注分類に含まれる食材で有効）
    '・ワークの[登録区分]は参照されない
    '・ワークの[優先順位]はNULLかソート用にのみ参照される（※発注分類指定時のみ有効）
    '・分類別棚卸区分＝1:発注分類単位の場合[G_中間分類棚卸F]を作るが、改めて[発注分類CD]が設定される。
    '  kensakuAjax_update.aspのafUpdateGChukanBunruiTanaoroshi_FromWorkを参照
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000 Then
        '発注分類指定時（発注分類1つ固定）
        xSql = xSql & ",[VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
        xSql = xSql & ",[VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[登録区分]"
        xSql = xSql & ",ISNULL(CONVERT(numeric, [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[優先順位]), 99999) AS 優先順位"
    Else
        xSql = xSql & ",CASE 食材情報.発注分類有無 WHEN 0 THEN NULL WHEN 1 THEN 9999 END AS 発注分類CD"
        xSql = xSql & ",CASE 食材情報.発注分類有無 WHEN 0 THEN NULL WHEN 1 THEN 0 END AS 登録区分"
        xSql = xSql & ",9999 AS 優先順位"
    End If
    xSql = xSql & ",食材情報.大分類CD"
    xSql = xSql & ",食材情報.中分類CD"
    xSql = xSql & ",食材情報.仕入先CD"
    xSql = xSql & ",食材情報.配送部門CD"
    xSql = xSql & ",食材情報.業者食材CD"
    xSql = xSql & ",食材情報.在庫取扱終了日"
    xSql = xSql & ",食材情報.単位CD"
    xSql = xSql & ",'' AS [単位名称]"
    xSql = xSql & ",食材情報.本部単価"
    xSql = xSql & ",食材情報.店舗単価 AS 棚卸単価"
    xSql = xSql & ",NULL AS 棚卸数"
    xSql = xSql & ",NULL AS [検索時棚卸金額]"
    xSql = xSql & ",? AS [直近棚卸日]"
    xSql = xSql & ",NULL AS [直近棚卸数]"
    Call xParameterList.AddVarchar(apstrShimeEndDate, 10)       '年月日:Varchar(10) ※締年月の月度終了日
    'FROM句
    xSql = xSql & " FROM "
    '食材情報サブクエリ
    xSql = xSql & "(SELECT"
    xSql = xSql & " 店舗使用食材.[企業CD]"
    xSql = xSql & ",店舗使用食材.[店舗CD]"
    xSql = xSql & ",? AS [部門CD]"
    Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    xSql = xSql & ",店舗使用食材.[企業食材CD]"
    xSql = xSql & ",店舗使用食材.[半製品区分]"
    xSql = xSql & ",店舗使用食材.[企業食材名称]"
    xSql = xSql & ",ISNULL(店舗使用食材.[規格], '') AS 規格"
    xSql = xSql & ",ISNULL(店舗使用食材.[大分類CD], 0) AS 大分類CD"
    xSql = xSql & ",ISNULL(店舗使用食材.[中分類CD], 0) AS 中分類CD"
    xSql = xSql & ",ISNULL(店舗使用食材.[仕入先CD], 0) AS 仕入先CD"
    xSql = xSql & ",ISNULL(店舗使用食材.[配送部門CD], 0) AS 配送部門CD"
    xSql = xSql & ",ISNULL(店舗使用食材.[業者食材CD], '') AS 業者食材CD"
    xSql = xSql & ",店舗使用食材.[取扱終了日_在庫] AS [在庫取扱終了日]"
    xSql = xSql & ",CASE WHEN 店舗使用食材.[半製品区分] = 1 OR 店舗使用食材.[配送部門CD] <> 0 OR 店舗使用食材.[配送区分] <> 0"
    xSql = xSql & " THEN 店舗使用食材.[本部在庫単位]"
    xSql = xSql & " ELSE ISNULL(店舗使用食材.[単価単位], 0)"
    xSql = xSql & " END AS [単位CD]"
    xSql = xSql & ",0 AS [本部単価]"
    xSql = xSql & ",0 AS [店舗単価]"
    xSql = xSql & ",CASE WHEN (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_発注分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_発注分類].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
    xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
    xSql = xSql & " AND [M_発注分類].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
    xSql = xSql & " AND [M_発注分類].[使用開始日] <= ?"
    xSql = xSql & " AND [M_発注分類].[使用終了日] >= ?"
    xSql = xSql & " AND [M_発注分類].[使用区分] IN (0, 2)"
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
    If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1 And apintBumon > 0 Then
        xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 1"    '1：店舗発注分類
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " WHERE [M_ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = 店舗使用食材.[企業CD]"
    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = 店舗使用食材.[店舗CD]"
    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = 店舗使用食材.[企業食材CD]"
    xSql = xSql & " AND [M_ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_業態ｵｰﾀﾞﾌﾞｯｸ] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [M_店舗].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
    xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
    xSql = xSql & " INNER JOIN [M_業態発注分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_業態発注分類].[企業CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
    xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[業態CD]"
    xSql = xSql & " AND [M_業態発注分類].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
    xSql = xSql & " AND [M_業態発注分類].[使用開始日] <= ?"
    xSql = xSql & " AND [M_業態発注分類].[使用終了日] >= ?"
    xSql = xSql & " AND [M_業態発注分類].[使用区分] IN (0, 2)"
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateTo, 10)     '使用開始日…Varchar(10)
    Call xParameterList.AddVarchar(apdateHacchuBunruiUseDateFrom, 10)   '使用終了日…Varchar(10)
    If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1 And apintBumon > 0 Then
        xSql = xSql & " INNER JOIN [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " ON [M_部門発注分類選択].[企業CD] = [M_店舗].[企業CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [M_店舗].[店舗CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
        xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
        xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = 0"    '0：業態発注分類
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " WHERE [M_店舗].[企業CD] = 店舗使用食材.[企業CD]"
    xSql = xSql & " AND [M_店舗].[店舗CD] = 店舗使用食材.[店舗CD]"
    xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = 店舗使用食材.[企業食材CD]"
    xSql = xSql & " AND [M_業態ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] > 0"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END AS 発注分類有無"
    xSql = xSql & " FROM #temp_tgf200_Work AS 店舗使用食材"
    xSql = xSql & ") AS 食材情報"
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000 Then
        '発注分類指定時
        'VM_店舗ｵｰﾀﾞﾌﾞｯｸ
        xSql = xSql & " LEFT JOIN [VM_店舗ｵｰﾀﾞﾌﾞｯｸ]"
        xSql = xSql & " ON [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[企業CD] = 食材情報.[企業CD]"
        xSql = xSql & " AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[店舗CD] = 食材情報.[店舗CD]"
        xSql = xSql & " AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[食材CD] = 食材情報.[企業食材CD]"
        If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1 And apintBumon > 0 Then
            xSql = xSql & " AND EXISTS "
            xSql = xSql & "(SELECT * FROM [M_部門発注分類選択] WITH(NOLOCK)"
            xSql = xSql & " WHERE [M_部門発注分類選択].[企業CD] = [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[企業CD]"
            xSql = xSql & " AND [M_部門発注分類選択].[店舗CD] = [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[店舗CD]"
            xSql = xSql & " AND [M_部門発注分類選択].[部門CD] = ?"
            xSql = xSql & " AND [M_部門発注分類選択].[発注分類CD] = [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD]"
            xSql = xSql & " AND [M_部門発注分類選択].[業店判断ﾌﾗｸﾞ] = CASE [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[登録区分] WHEN 0 THEN 1 WHEN 1 THEN 0 END"
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
        End If
    End If
    'WHERE句
    xSql = xSql & " WHERE 食材情報.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    If apobjZaikoCtl.intTanaRironUseKubun = P_CON_TANA_RIRON_USE_KUBUN_ZERO Then
        'M_在庫ｺﾝﾄﾛｰﾙ.棚卸理論値使用区分＝0（棚卸数=0とする）
        If apintTanaoroshiInputStatus <> P_CON_TANAOROSHI_INPUT_STATUS_INPUT Then
            xSql = xSql & " AND 食材情報.在庫取扱終了日 >= ?"
            Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '在庫取扱終了日:Varchar(10) ※棚卸実施日
        End If
    End If
    '検索条件：発注分類
    '★「apblnShowOnlyZaikoPositive Or apblnFilterNoUseShokuzai」の場合、指定発注分類以外も含める
    '★そうでない場合は指定発注分類のみ
    If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000 Then
        '発注分類指定
        If apblnShowOnlyZaikoPositive Or apblnFilterNoUseShokuzai Then
            xSql = xSql & " AND (([VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = ? AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[登録区分] = ?)"
            xSql = xSql & " OR ([VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] IS NULL AND EXISTS "
            xSql = xSql & "(SELECT * FROM [G_在庫F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫F].[企業CD] = 食材情報.[企業CD]"
            xSql = xSql & " AND [G_在庫F].[店舗CD] = 食材情報.[店舗CD]"
            xSql = xSql & " AND [G_在庫F].[部門CD] = 食材情報.[部門CD]"
            xSql = xSql & " AND [G_在庫F].[企業食材CD] = 食材情報.[企業食材CD]"
            xSql = xSql & ")"
            xSql = xSql & ")"
            xSql = xSql & ")"
        Else
            xSql = xSql & " AND ([VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[発注分類CD] = ? AND [VM_店舗ｵｰﾀﾞﾌﾞｯｸ].[登録区分] = ?)"
        End If
        If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
            '店舗発注分類
            Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        Else
            '業態発注分類
            Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(1)                               '登録区分:Integer
        End If
    ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
        '888888888:"いずれの発注分類にも含まれない食材"
        xSql = xSql & " AND 食材情報.発注分類有無 = 0"
    ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY Then
        '999999999:"いずれかの発注分類に含まれる食材"
        If apblnShowOnlyZaikoPositive Or apblnFilterNoUseShokuzai Then
            'いずれかの発注分類に含まれる食材＋指定発注分類以外⇒全部
        Else
            xSql = xSql & " AND 食材情報.発注分類有無 = 1"
        End If
    End If
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1a")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1a", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear


    '売価情報の一時テーブル登録
    xSql = ""
    xSql = xSql & " INSERT INTO WG_棚卸入力2015_単価更新 "
    xSql = xSql & " (作成日時 "
    xSql = xSql & " ,AspitID "
    xSql = xSql & " ,企業CD "
    xSql = xSql & " ,店舗CD "
    xSql = xSql & " ,企業食材CD "
    xSql = xSql & " ,開始日 "
    xSql = xSql & " ,終了日 "
    xSql = xSql & " ,半製品区分 "
    xSql = xSql & " ,本部売価 "
    xSql = xSql & " ,店舗売価 "
    xSql = xSql & " ,配送部門CD "
    xSql = xSql & " ,新半製品開始日 "
    xSql = xSql & " ,半製品原価 "
    xSql = xSql & " ,新半製品原価 "
    xSql = xSql & " ,振替単価適用区分 "
    xSql = xSql & " ,新振替単価適用区分 "
    xSql = xSql & " ,新振替単価開始日 "
    xSql = xSql & " ,振替単価 "
    xSql = xSql & " ,新振替単価) "
    xSql = xSql & " SELECT "
    xSql = xSql & "  ? AS 作成日時 "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    xSql = xSql & " ,? AS AspitID "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " ,企業CD "
    xSql = xSql & " ,店舗CD "
    xSql = xSql & " ,企業食材CD "
    xSql = xSql & " ,開始日 "
    xSql = xSql & " ,終了日 "
    xSql = xSql & " ,半製品区分 "
    xSql = xSql & " ,本部売価 "
    xSql = xSql & " ,店舗売価 "
    xSql = xSql & " ,配送部門CD "
    xSql = xSql & " ,新半製品開始日 "
    xSql = xSql & " ,半製品原価 "
    xSql = xSql & " ,新半製品原価 "
    xSql = xSql & " ,振替単価適用区分 "
    xSql = xSql & " ,新振替単価適用区分 "
    xSql = xSql & " ,新振替単価開始日 "
    xSql = xSql & " ,振替単価 "
    xSql = xSql & " ,新振替単価 "
    Set xObjArgument = New Argument_TenpoShiyoShokuzai   
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True
    xSql = xSql & " FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) &" )AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " WHERE 企業CD = ? "
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xSql = xSql & " AND EXISTS ("
    xSql = xSql & " SELECT * FROM WG_棚卸入力2015 WITH(NOLOCK) "
    xSql = xSql & " WHERE WG_棚卸入力2015.[作成日時] = ? "
    xSql = xSql & " AND WG_棚卸入力2015.[AspitID] = ? "
    xSql = xSql & " AND WG_棚卸入力2015.[企業CD] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xSql = xSql & " AND WG_棚卸入力2015.企業CD = 店舗使用食材.企業CD  "
    xSql = xSql & " AND WG_棚卸入力2015.店舗CD = 店舗使用食材.店舗CD  "
    xSql = xSql & " AND WG_棚卸入力2015.企業食材CD = 店舗使用食材.企業食材CD  "
    xSql = xSql & " ) "
    xSql = xSql & " AND 店舗使用食材.開始日 <= ? "
    xSql = xSql & " AND 店舗使用食材.終了日 > ? "
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '開始日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '終了日:Varchar(10) ※棚卸実施日
    xSql = xSql & " OPTION (RECOMPILE) "
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:売価一時登録")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:売価一時登録", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp):売価一時登録", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    
    
    '売価情報の更新
    xSql = ""
    xSql = xSql & "UPDATE WG_棚卸入力2015 SET "
    xSql = xSql & " 本部単価 ="
    xSql = xSql & " ISNULL(CASE 店舗使用食材.[半製品区分]"
    xSql = xSql & " WHEN 0 THEN 店舗使用食材.[本部売価]"
    xSql = xSql & " WHEN 1 THEN CASE WHEN 店舗使用食材.[新半製品開始日] <= ? THEN 店舗使用食材.[新半製品原価] ELSE 店舗使用食材.[半製品原価] END"
    xSql = xSql & " END, 0)"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新半製品開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & ", 棚卸単価 ="
    xSql = xSql & "ISNULL(CASE 店舗使用食材.[半製品区分]"
    xSql = xSql & " WHEN 0"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN 店舗使用食材.[配送部門CD] = 0"
    xSql = xSql & "  THEN 店舗使用食材.[店舗売価]"
    xSql = xSql & "  ELSE"
    xSql = xSql & "   CASE WHEN 店舗使用食材.[新振替単価開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新振替単価開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "   THEN"
    xSql = xSql & "    CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & "    WHEN 0 THEN ROUND(店舗使用食材.[店舗売価] * (1 + 店舗使用食材.[新振替単価] * 0.01), 2)"
    xSql = xSql & "    WHEN 1 THEN 店舗使用食材.[店舗売価] + 店舗使用食材.[新振替単価]"
    xSql = xSql & "    WHEN 2 THEN 店舗使用食材.[新振替単価]"
    xSql = xSql & "    END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "    CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & "    WHEN 0 THEN ROUND(店舗使用食材.[店舗売価] * (1 + 店舗使用食材.[振替単価] * 0.01), 2)"
    xSql = xSql & "    WHEN 1 THEN 店舗使用食材.[店舗売価] + 店舗使用食材.[振替単価]"
    xSql = xSql & "    WHEN 2 THEN 店舗使用食材.[振替単価]"
    xSql = xSql & "    END"
    xSql = xSql & "   END"
    xSql = xSql & "  END"
    xSql = xSql & " WHEN 1"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN 店舗使用食材.[新半製品開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新半製品開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "  THEN"
    xSql = xSql & "   CASE WHEN 店舗使用食材.[配送部門CD] = 0"
    xSql = xSql & "   THEN 店舗使用食材.[新半製品原価]"
    xSql = xSql & "   ELSE"
    xSql = xSql & "    CASE WHEN 店舗使用食材.[新振替単価開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新振替単価開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "    THEN"
    xSql = xSql & "     CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[新半製品原価] * (1 + 店舗使用食材.[新振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[新半製品原価] + 店舗使用食材.[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    ELSE"
    xSql = xSql & "     CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[新半製品原価] * (1 + 店舗使用食材.[振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[新半製品原価] + 店舗使用食材.[振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    END"
    xSql = xSql & "   END"
    xSql = xSql & "  ELSE"
    xSql = xSql & "   CASE WHEN 店舗使用食材.[配送部門CD] = 0"
    xSql = xSql & "   THEN 店舗使用食材.[半製品原価]"
    xSql = xSql & "   ELSE"
    xSql = xSql & "    CASE WHEN 店舗使用食材.[新振替単価開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新振替単価開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "    THEN"
    xSql = xSql & "     CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[半製品原価] * (1 + 店舗使用食材.[新振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[半製品原価] + 店舗使用食材.[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    ELSE"
    xSql = xSql & "     CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[半製品原価] * (1 + 店舗使用食材.[振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[半製品原価] + 店舗使用食材.[振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    END"
    xSql = xSql & "   END"
    xSql = xSql & "  END"
    xSql = xSql & " END, 0)"
    xSql = xSql & "FROM WG_棚卸入力2015 "
    xSql = xSql & " LEFT JOIN WG_棚卸入力2015_単価更新 AS 店舗使用食材 WITH(NOLOCK) "
    xSql = xSql & " ON WG_棚卸入力2015.作成日時 = 店舗使用食材.作成日時 "
    xSql = xSql & " AND WG_棚卸入力2015.AspitID = 店舗使用食材.AspitID "
    xSql = xSql & " AND WG_棚卸入力2015.企業CD = 店舗使用食材.企業CD "
    xSql = xSql & " AND WG_棚卸入力2015.店舗CD = 店舗使用食材.店舗CD "
    xSql = xSql & " AND WG_棚卸入力2015.企業食材CD = 店舗使用食材.企業食材CD "
    xSql = xSql & " AND 店舗使用食材.開始日 <= ? "
    xSql = xSql & " AND 店舗使用食材.終了日 > ? "
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '開始日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '終了日:Varchar(10) ※棚卸実施日
    xSql = xSql & " WHERE WG_棚卸入力2015.[作成日時] = ?"
    xSql = xSql & " AND WG_棚卸入力2015.[AspitID] = ?"
    xSql = xSql & " AND WG_棚卸入力2015.[企業CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
  
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:売価更新")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:売価更新", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp):売価更新", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    
    If apintIncludeKeihiKamokuShokuzai = P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE Then
        '経費科目食材を含まない場合
        'SQL文(経費科目食材を削除)
        xSql = ""
        xSql = xSql & "DELETE FROM [WG_棚卸入力2015]"
        xSql = xSql & " WHERE [作成日時] = ?"
        xSql = xSql & " AND [AspitID] = ?"
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換1 WITH(NOLOCK)"
        xSql = xSql & " ON 変換1.[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND 変換1.[店舗CD] = ?"
        xSql = xSql & " AND 変換1.[部門CD] = ?"
        xSql = xSql & " AND 変換1.[大分類CD] = [WG_棚卸入力2015].[大分類CD]"
        xSql = xSql & " AND 変換1.[中分類CD] = [WG_棚卸入力2015].[中分類CD]"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換2 WITH(NOLOCK)"
        xSql = xSql & " ON 変換2.[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND 変換2.[店舗CD] = ?"
        xSql = xSql & " AND 変換2.[部門CD] = ?"
        xSql = xSql & " AND 変換2.[大分類CD] = [WG_棚卸入力2015].[大分類CD]"
        xSql = xSql & " AND 変換2.[中分類CD] = 0"
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換3 WITH(NOLOCK)"
        xSql = xSql & " ON 変換3.[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND 変換3.[店舗CD] = 0"
        xSql = xSql & " AND 変換3.[部門CD] = ?"
        xSql = xSql & " AND 変換3.[大分類CD] = [WG_棚卸入力2015].[大分類CD]"
        xSql = xSql & " AND 変換3.[中分類CD] = [WG_棚卸入力2015].[中分類CD]"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換4 WITH(NOLOCK)"
        xSql = xSql & " ON 変換4.[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND 変換4.[店舗CD] = 0"
        xSql = xSql & " AND 変換4.[部門CD] = ?"
        xSql = xSql & " AND 変換4.[大分類CD] = [WG_棚卸入力2015].[大分類CD]"
        xSql = xSql & " AND 変換4.[中分類CD] = 0"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
        xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
        xSql = xSql & " ON [M_大分類].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = [WG_棚卸入力2015].[大分類CD]"
        xSql = xSql & " WHERE [M_科目].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL(変換1.[変換後科目CD],ISNULL(変換2.[変換後科目CD],ISNULL(変換3.[変換後科目CD],ISNULL(変換4.[変換後科目CD],[M_大分類].[科目CD]))))"
        xSql = xSql & " AND [M_科目].[経費区分] = 1"
        xSql = xSql & ")"
        xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
        'DELETE実行
        Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1b")
        Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1b", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear
    End If
    
    '検索条件：棚卸入力状況
    xSql = ""
    xSql = xSql & "DELETE FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    xSql = xSql & " AND [企業CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Select Case apintTanaoroshiInputStatus
    Case P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT
        '棚卸入力ありの食材を削除
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_棚卸F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [G_棚卸F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [G_棚卸F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
        xSql = xSql & " AND [G_棚卸F].[年月日] = [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " AND [G_棚卸F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ")"
    Case P_CON_TANAOROSHI_INPUT_STATUS_INPUT
        '棚卸入力のない食材を削除
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [G_棚卸F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [G_棚卸F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [G_棚卸F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [G_棚卸F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
        xSql = xSql & " AND [G_棚卸F].[年月日] = [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " AND [G_棚卸F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ")"
    Case P_CON_TANAOROSHI_INPUT_STATUS_ALL
    End Select
    If apintTanaoroshiInputStatus = P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT Or apintTanaoroshiInputStatus = P_CON_TANAOROSHI_INPUT_STATUS_INPUT Then
        xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
        'DELETE実行
        Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1c")
        Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1c", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If
    xParameterList.Clear
    
    '検索条件：未使用食材絞込
    If apblnFilterNoUseShokuzai Then
        xstrBeginYM = Left(cfFormatDateYMD(DateAdd("m", (1 - apintMonthOfNoUseForFilter), apstrTanaoroshiGatsudo & "/01")), 7)
        'SQL文(発注分類未設定食材について、指定期間で動きが無い食材を削除)
        xSql = ""
        xSql = xSql & "DELETE FROM [WG_棚卸入力2015]"
        xSql = xSql & " WHERE [作成日時] = ?"
        xSql = xSql & " AND [AspitID] = ?"
        xSql = xSql & " AND [企業CD] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [発注分類CD] IS NULL"
        xSql = xSql & " AND NOT "
        If True Then
            '指定月度が在庫年月の翌月の場合、翌月項目の動きをチェック
            xSql = xSql & "(EXISTS "
            xSql = xSql & "(SELECT * FROM [G_在庫F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
            xSql = xSql & " AND [G_在庫F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
            xSql = xSql & " AND [G_在庫F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
            xSql = xSql & " AND [G_在庫F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
            xSql = xSql & " AND [G_在庫F].[年月] < ?"
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
            xSql = xSql & " AND"
            xSql = xSql & " (  [G_在庫F].[当月末棚卸数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月仕入入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月本部移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月移動出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月売上出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月入力出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月ﾒﾆｭｰ廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月食材廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月棚卸出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月生産出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[翌月生産入庫数] <> 0"
            xSql = xSql & " )"
            xSql = xSql & ")"
        End If
        If True Then
            '在庫年月が検査開始月度～指定月度の場合、当月項目の動きをチェック
            xSql = xSql & " OR EXISTS "
            xSql = xSql & "(SELECT * FROM [G_在庫F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
            xSql = xSql & " AND [G_在庫F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
            xSql = xSql & " AND [G_在庫F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
            xSql = xSql & " AND [G_在庫F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
            xSql = xSql & " AND [G_在庫F].[年月] BETWEEN ? AND ?"
            Call xParameterList.AddVarchar(xstrBeginYM, 7)              '年月:Varchar(7)
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
            xSql = xSql & " AND"
            xSql = xSql & " (  [G_在庫F].[前月末棚卸数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月仕入入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月本部移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月移動出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月売上出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月入力出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月ﾒﾆｭｰ廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月食材廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月棚卸出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月生産出庫数] <> 0"
            xSql = xSql & " OR [G_在庫F].[当月生産入庫数] <> 0"
            xSql = xSql & " )"
            xSql = xSql & ")"
        End If
        If xstrBeginYM <= apobjZaikoCtl.strShimeYM Then
            '検査開始月度が締年月以前の場合、在庫履歴の動きをチェック
            xSql = xSql & " OR EXISTS "
            xSql = xSql & " (SELECT * FROM [G_在庫履歴F] WITH(NOLOCK)"
            xSql = xSql & " WHERE [G_在庫履歴F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
            xSql = xSql & " AND [G_在庫履歴F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
            xSql = xSql & " AND [G_在庫履歴F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
            xSql = xSql & " AND [G_在庫履歴F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
            xSql = xSql & " AND [G_在庫履歴F].[年月] BETWEEN ? AND ?"
            Call xParameterList.AddVarchar(xstrBeginYM, 7)              '年月:Varchar(7)
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
            xSql = xSql & " AND"
            xSql = xSql & " (  [G_在庫履歴F].[前月末棚卸数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月仕入入庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月本部移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月移動入庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月移動出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月売上出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月入力出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月ﾒﾆｭｰ廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月食材廃棄数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月棚卸出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月生産出庫数] <> 0"
            xSql = xSql & " OR [G_在庫履歴F].[当月生産入庫数] <> 0"
            xSql = xSql & " )"
            xSql = xSql & ")"
        End If
        xSql = xSql & ")"
        xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
        'DELETE実行
        Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1d")
        Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1d", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If
    xParameterList.Clear
    
    
    'SQL文([直近棚卸数]の更新)
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [直近棚卸数] = [G_在庫F].[前月末棚卸数]"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [G_在庫F] WITH(NOLOCK)"
    xSql = xSql & " ON [G_在庫F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_在庫F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND [G_在庫F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
    xSql = xSql & " AND [G_在庫F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1e")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1e", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    
    
    If apstrTanaoroshiGatsudo <= apobjZaikoCtl.strShimeYM Then
        'SQL文([棚卸単価]の更新)
        xSql = ""
        xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
        xSql = xSql & " [棚卸単価] = ISNULL([G_在庫履歴F].[当月末棚卸単価], [WG_棚卸入力2015].棚卸単価)"
        xSql = xSql & " FROM [G_在庫履歴F] WITH(NOLOCK)"
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
        xSql = xSql & " AND [G_在庫履歴F].[年月] = ?"
        Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Numeric(4, 0)
        xSql = xSql & " AND [G_在庫履歴F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [G_在庫履歴F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [G_在庫履歴F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
        xSql = xSql & " AND [G_在庫履歴F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
        'UPDATE実行
        Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1f")
        Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1f", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear
    End If
    
    
    'SQL文([棚卸数]、[検索時棚卸金額]の更新)
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸数] = CASE WHEN ([WG_棚卸入力2015].[在庫取扱終了日] < [WG_棚卸入力2015].[年月日] And [G_棚卸F].[棚卸数] IS NULL) THEN 0 ELSE [G_棚卸F].[棚卸数] END"
    xSql = xSql & ",[検索時棚卸金額] = [G_棚卸F].[棚卸金額]"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [G_棚卸F] WITH(NOLOCK)"
    xSql = xSql & " ON [G_棚卸F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_棚卸F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND [G_棚卸F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
    xSql = xSql & " AND [G_棚卸F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [G_棚卸F].[年月日] = [WG_棚卸入力2015].[年月日]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1g")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:1g", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [単位名称] = TMP.[単位名称]"
    xSql = xSql & ",[棚卸単位変換倍率] = TMP.[棚卸単位変換倍率]"
    xSql = xSql & ",[前回棚卸数] = TMP.[前回棚卸数]"
    xSql = xSql & ",[前回棚卸金額] = TMP.[前回棚卸金額]"
    xSql = xSql & ",[直近棚卸日] = TMP.[直近棚卸日]"
    xSql = xSql & ",[直近棚卸数] = TMP.[直近棚卸数]"
    xSql = xSql & ",[前回棚卸金額_出力用] = TMP.[出力用前回棚卸金額]"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",[M_単位].[単位名称]"
    If apobjZaikoCtl.intTankaTaniUseKubun = P_CON_TANKA_TANI_USE_KUBUN_TANA_PRIORITY Then
        xSql = xSql & ",CONVERT(DECIMAL(23,15), ISNULL([M_棚卸単位変換].[変換倍率], 1)) AS 棚卸単位変換倍率"
    Else
        xSql = xSql & ",1 AS 棚卸単位変換倍率"
    End If
    xSql = xSql & ",前回棚卸.[棚卸数] AS [前回棚卸数]"
    xSql = xSql & ",前回棚卸.[棚卸金額] AS [前回棚卸金額]"
    xSql = xSql & ",ISNULL(直近棚卸.[年月日], [WG_棚卸入力2015].[直近棚卸日]) AS [直近棚卸日]"
    xSql = xSql & ",ISNULL(直近棚卸.[棚卸数], [WG_棚卸入力2015].[直近棚卸数]) AS [直近棚卸数]"
    xSql = xSql & ",CASE "
    xSql = xSql & "   WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 AND "
    xSql = xSql & "   ( CASE WHEN 前回棚卸.[年月日] >= 店舗使用食材.[新消費税区分開始日]"
    xSql = xSql & "     THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
    xSql = xSql & "     ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
    xSql = xSql & "     END ) = 1 "
    xSql = xSql & "   THEN ROUND( "
    xSql = xSql & "       CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
    xSql = xSql & "       THEN dbo.fn_金額計算_小数端数処理( (前回棚卸.[棚卸単価] * 100) / ( 100 + ( CASE WHEN 前回棚卸.[年月日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "       ELSE dbo.fn_金額計算_小数端数処理( (前回棚卸.[棚卸単価] * 100) / ( 100 + ( CASE WHEN 前回棚卸.[年月日] >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "       END * ISNULL(前回棚卸.[棚卸数], 0), 0 ) "
    xSql = xSql & "   ELSE 前回棚卸.[棚卸金額] "
    xSql = xSql & "   END AS 出力用前回棚卸金額 "
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    If apobjZaikoCtl.intTankaTaniUseKubun = P_CON_TANKA_TANI_USE_KUBUN_TANA_PRIORITY Then
        'M_棚卸単位変換
        xSql = xSql & " LEFT JOIN [M_棚卸単位変換] WITH(NOLOCK)"
        xSql = xSql & " ON [M_棚卸単位変換].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[仕入先CD] = [WG_棚卸入力2015].[仕入先CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[配送部門CD] = [WG_棚卸入力2015].[配送部門CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[業者食材CD] = [WG_棚卸入力2015].[業者食材CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[単価単位] = [WG_棚卸入力2015].[単位CD]"
    End If
    'M_単位
    xSql = xSql & " LEFT JOIN [M_単位] WITH(NOLOCK)"
    If apobjZaikoCtl.intTankaTaniUseKubun = P_CON_TANKA_TANI_USE_KUBUN_TANA_PRIORITY Then
        xSql = xSql & " ON [M_単位].[単位CD] = ISNULL([M_棚卸単位変換].[変換後単価単位], [WG_棚卸入力2015].[単位CD])"
    Else
        xSql = xSql & " ON [M_単位].[単位CD] = [WG_棚卸入力2015].[単位CD]"
    End If
    '前回棚卸
    xSql = xSql & " LEFT JOIN [G_棚卸F] AS 前回棚卸 WITH(NOLOCK)"
    xSql = xSql & " ON 前回棚卸.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 前回棚卸.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND 前回棚卸.[部門CD] = ?"
    xSql = xSql & " AND 前回棚卸.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND 前回棚卸.[年月日] = ?"
    Call xParameterList.AddNumeric(apintBumon, 4, 0)            '部門CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '年月日:Varchar(10) ※前回棚卸日
    '直近棚卸
    xSql = xSql & " LEFT JOIN [G_棚卸F] AS 直近棚卸 WITH(NOLOCK)"
    xSql = xSql & " ON 直近棚卸.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 直近棚卸.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND 直近棚卸.[部門CD] = ?"
    xSql = xSql & " AND 直近棚卸.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND 直近棚卸.[年月日] > ?"
    xSql = xSql & " AND 直近棚卸.[年月日] < ?"
    Call xParameterList.AddNumeric(apintBumon, 4, 0)            '部門CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrShimeEndDate, 10)       '年月日:Varchar(10) ※締年月の月度終了日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [G_棚卸F] AS TMP_TABLE WITH(NOLOCK)"
    xSql = xSql & " WHERE TMP_TABLE.[企業CD] = 直近棚卸.[企業CD]"
    xSql = xSql & " AND TMP_TABLE.[店舗CD] = 直近棚卸.[店舗CD]"
    xSql = xSql & " AND TMP_TABLE.[部門CD] = 直近棚卸.[部門CD]"
    xSql = xSql & " AND TMP_TABLE.[企業食材CD] = 直近棚卸.[企業食材CD]"
    xSql = xSql & " AND TMP_TABLE.[年月日] > 直近棚卸.[年月日]"
    xSql = xSql & " AND TMP_TABLE.[年月日] > ?"
    xSql = xSql & " AND TMP_TABLE.[年月日] < ?"
    Call xParameterList.AddVarchar(apstrShimeEndDate, 10)       '年月日:Varchar(10) ※締年月の月度終了日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & ")"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai 
    xObjArgument.Select_KigyoItem = False
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = False
    xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
    xSql = xSql & "     ON 店舗使用食材.[企業CD] = WG_棚卸入力2015.[企業CD]"
    xSql = xSql & "     AND 店舗使用食材.[店舗CD] = WG_棚卸入力2015.[店舗CD]"
    xSql = xSql & "     AND 店舗使用食材.[企業食材CD] = WG_棚卸入力2015.[企業食材CD]" 
    xSql = xSql & "     AND 店舗使用食材.[開始日] <= ? "
    xSql = xSql & "     AND 店舗使用食材.[終了日] > ? "
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '年月日:Varchar(10) ※前回棚卸日
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '年月日:Varchar(10) ※前回棚卸日
    Set xObjArgument = Nothing
    xSql = xSql & " LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ "
    xSql = xSql & "     ON M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] = WG_棚卸入力2015.[企業CD] "
    xSql = xSql & " LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
    xSql = xSql & "     ON WG_棚卸入力2015.[企業CD] = M_企業仕入先.[企業CD] "
    xSql = xSql & "     AND 店舗使用食材.[仕入先CD] = M_企業仕入先.[仕入先CD] "
    xSql = xSql & " LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "     ON M_ｺﾝﾄﾛｰﾙ.[ID] = 1 "
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:2")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:2", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_InsertShokuzai_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_InsertShokuzai_MeisaiSearch:OUT")
    
    Set xParameterList = Nothing
    
    afInsertWork_InsertShokuzai_MeisaiSearch = True
    
End Function


Function afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch
'*  機能概要    : 半製品のマスタ単価を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xObjArgument
    Dim xObjRecipe
    Dim xResult
    Dim xRcdCount
    
    afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文(レシピ展開要否チェック)
    xSql = ""
    xSql = xSql & "SELECT * FROM [WG_棚卸入力2015]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[半製品区分] = 1"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND (EXISTS "
    xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND レシピ.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & " OR EXISTS "
    xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ"
    xSql = xSql & " WHERE レシピ.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND レシピ.[業態CD] = 0"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
    xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
    xSql = xSql & ")"
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品]"
    xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        'SQL_SUCCESS→レシピ展開実施
        xParameterList.Clear()
        'SQL文(レシピ展開対象登録)
        xSql = ""
        xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[作成日時]"
        xSql = xSql & ",[企業CD]"
        xSql = xSql & ",[業態CD]"
        xSql = xSql & ",[店舗CD]"
        xSql = xSql & ",[メニューCD]"
        xSql = xSql & ",[メニュー区分]"
        xSql = xSql & ",[事前登録フラグ]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID:Varchar(20)
        xSql = xSql & ",[WG_棚卸入力2015].[作成日時]"
        xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
        xSql = xSql & ",0 AS [業態CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD] AS [メニューCD]"
        xSql = xSql & ",1 AS [メニュー区分]"
        xSql = xSql & ",1 AS [事前登録フラグ]"
        xSql = xSql & " FROM [WG_棚卸入力2015]"
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[半製品区分] = 1"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        xSql = xSql & " AND NOT EXISTS "
        xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品]"
        xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ")"
        xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
        'INSERT実行
        Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:1")
        Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:1", xSql, xParameterList)
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        
        'レシピ展開実行
        On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Hanseihin
        Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
        If err <> 0 Then
            Call csOutputLogTxt(Err.Number, "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch(kensakuLoad_meisai.asp):" & Err.Description & "【CreateObjectエラー】", "Error", apstrLogName)
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        End If
        Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
        xResult = xObjRecipe.ExpandRecipe_Hanseihin(Session.SessionID, apstrWorkCreateDate, aplngKigyo, apintTenpoCd, "")
        If err <> 0 Or xResult <> 0 Then
            Call csOutputLogTxt(Err.Number, "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch(kensakuLoad_meisai.asp):" & Err.Description & "【レシピ展開エラー】", "Error", apstrLogName)
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        End If
        On Error GoTo 0
    Case SQL_DATA_NONE
        'OK
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '半製品の単価計算用のワークを作成
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WG_棚卸入力半製品展開2015] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[企業食材単価]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT DISTINCT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[TMP_レシピ展開_半製品].[企業食材CD]"
    xSql = xSql & ",0 AS [企業食材単価]"
    xSql = xSql & ",[WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [TMP_レシピ展開_半製品] WITH(NOLOCK)"
    xSql = xSql & " ON [TMP_レシピ展開_半製品].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[開始日] <= ?"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[終了日] > ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[上位配送部門設定区分] = 0" '上位に配送設定半製品無し
    xSql = xSql & " AND ([TMP_レシピ展開_半製品].[配送部門設定区分] = 1"    '配送部門設定有り
    xSql = xSql & " OR [TMP_レシピ展開_半製品].[半製品区分] = 0"            '食材
    xSql = xSql & " OR [TMP_レシピ展開_半製品].[階層番号] = 4"              '最下層
    xSql = xSql & ")"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:2")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:2", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '企業食材単価を更新
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力半製品展開2015] SET"
    xSql = xSql & " [企業食材単価] = ISNULL(TMP.企業食材単価, 0)"
    xSql = xSql & " FROM ("
    xSql = xSql & "SELECT"
    xSql = xSql & " 店舗使用食材.[企業CD]"
    xSql = xSql & ",店舗使用食材.[店舗CD]"
    xSql = xSql & ",店舗使用食材.[企業食材CD]"
    xSql = xSql & ",ISNULL(CASE 店舗使用食材.[半製品区分]"
    xSql = xSql & " WHEN 0"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN 店舗使用食材.[配送部門CD] = 0"
    xSql = xSql & "  THEN 店舗使用食材.[店舗売価]"
    xSql = xSql & "  ELSE"
    xSql = xSql & "   CASE WHEN 店舗使用食材.[新振替単価開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新振替単価開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "   THEN"
    xSql = xSql & "    CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & "    WHEN 0 THEN ROUND(店舗使用食材.[店舗売価] * (1 + 店舗使用食材.[新振替単価] * 0.01), 2)"
    xSql = xSql & "    WHEN 1 THEN 店舗使用食材.[店舗売価] + 店舗使用食材.[新振替単価]"
    xSql = xSql & "    WHEN 2 THEN 店舗使用食材.[新振替単価]"
    xSql = xSql & "    END"
    xSql = xSql & "   ELSE"
    xSql = xSql & "    CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & "    WHEN 0 THEN ROUND(店舗使用食材.[店舗売価] * (1 + 店舗使用食材.[振替単価] * 0.01), 2)"
    xSql = xSql & "    WHEN 1 THEN 店舗使用食材.[店舗売価] + 店舗使用食材.[振替単価]"
    xSql = xSql & "    WHEN 2 THEN 店舗使用食材.[振替単価]"
    xSql = xSql & "    END"
    xSql = xSql & "   END"
    xSql = xSql & "  END"
    xSql = xSql & " WHEN 1"
    xSql = xSql & " THEN"
    xSql = xSql & "  CASE WHEN 店舗使用食材.[新半製品開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新半製品開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "  THEN"
    xSql = xSql & "   CASE WHEN 店舗使用食材.[配送部門CD] = 0"
    xSql = xSql & "   THEN 店舗使用食材.[新半製品原価]"
    xSql = xSql & "   ELSE"
    xSql = xSql & "    CASE WHEN 店舗使用食材.[新振替単価開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新振替単価開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "    THEN"
    xSql = xSql & "     CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[新半製品原価] * (1 + 店舗使用食材.[新振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[新半製品原価] + 店舗使用食材.[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    ELSE"
    xSql = xSql & "     CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[新半製品原価] * (1 + 店舗使用食材.[振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[新半製品原価] + 店舗使用食材.[振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    END"
    xSql = xSql & "   END"
    xSql = xSql & "  ELSE"
    xSql = xSql & "   CASE WHEN 店舗使用食材.[配送部門CD] = 0"
    xSql = xSql & "   THEN 店舗使用食材.[半製品原価]"
    xSql = xSql & "   ELSE"
    xSql = xSql & "    CASE WHEN 店舗使用食材.[新振替単価開始日] <= ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '新振替単価開始日:Varchar(10) ※棚卸実施日
    xSql = xSql & "    THEN"
    xSql = xSql & "     CASE 店舗使用食材.[新振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[半製品原価] * (1 + 店舗使用食材.[新振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[半製品原価] + 店舗使用食材.[新振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[新振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    ELSE"
    xSql = xSql & "     CASE 店舗使用食材.[振替単価適用区分]"
    xSql = xSql & "     WHEN 0 THEN ROUND(店舗使用食材.[半製品原価] * (1 + 店舗使用食材.[振替単価] * 0.01), 2)"
    xSql = xSql & "     WHEN 1 THEN 店舗使用食材.[半製品原価] + 店舗使用食材.[振替単価]"
    xSql = xSql & "     WHEN 2 THEN 店舗使用食材.[振替単価]"
    xSql = xSql & "     END"
    xSql = xSql & "    END"
    xSql = xSql & "   END"
    xSql = xSql & "  END"
    xSql = xSql & " END, 0) AS 企業食材単価"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai 
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
    xObjArgument.Select_BaikaItem = True
    xSql = xSql & " FROM (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & " WHERE 店舗使用食材.[企業CD] = ?"
    xSql = xSql & " AND 店舗使用食材.[店舗CD] = ?"
    xSql = xSql & " AND 店舗使用食材.[開始日] <= ?"
    xSql = xSql & " AND 店舗使用食材.[終了日] > ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '開始日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '終了日:Varchar(10) ※棚卸実施日
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力半製品展開2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[企業CD] = TMP.企業CD"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[店舗CD] = TMP.店舗CD"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[企業食材CD] = TMP.企業食材CD"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:3")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:3", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    '半製品の棚卸単価を更新
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸単価] = ISNULL(TMP.棚卸単価, [WG_棚卸入力2015].[棚卸単価])"
    xSql = xSql & " FROM ("
    xSql = xSql & "SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",NULLIF(ROUND(SUM([WG_棚卸入力半製品展開2015].[企業食材単価] * [TMP_レシピ展開_半製品].[食材利用量]), 2), 0) AS 棚卸単価"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [TMP_レシピ展開_半製品] WITH(NOLOCK)"
    xSql = xSql & " ON [TMP_レシピ展開_半製品].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[開始日] <= ?"
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[終了日] > ?"
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[上位配送部門設定区分] = 0" '上位に配送設定半製品無し
    xSql = xSql & " AND ([TMP_レシピ展開_半製品].[配送部門設定区分] = 1"    '配送部門設定有り
    xSql = xSql & " OR [TMP_レシピ展開_半製品].[半製品区分] = 0"            '食材
    xSql = xSql & " OR [TMP_レシピ展開_半製品].[階層番号] = 4"              '最下層
    xSql = xSql & ")"
    xSql = xSql & " LEFT JOIN [WG_棚卸入力半製品展開2015] WITH(NOLOCK)"
    xSql = xSql & " ON [WG_棚卸入力半製品展開2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[企業CD] = [TMP_レシピ展開_半製品].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[店舗CD] = [TMP_レシピ展開_半製品].[店舗CD]"
    xSql = xSql & " AND [WG_棚卸入力半製品展開2015].[企業食材CD] = [TMP_レシピ展開_半製品].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [TMP_レシピ展開_半製品].[上位配送部門設定区分] = 0" '上位に配送設定半製品無し
    xSql = xSql & " AND ([TMP_レシピ展開_半製品].[配送部門設定区分] = 1"    '配送部門設定有り
    xSql = xSql & " OR [TMP_レシピ展開_半製品].[半製品区分] = 0"            '食材
    xSql = xSql & " OR [TMP_レシピ展開_半製品].[階層番号] = 4"              '最下層
    xSql = xSql & ")"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:4")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch:4", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWork_UpdateHanseihinRecipeTanka_MeisaiSearch = True
    
End Function


Function afInsertWork_UpdateTanka_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateTanka_MeisaiSearch
'*  機能概要    : マスタ単価を適用しないケース向けの単価を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xTenpoKubun
    Dim xTouNyukoKingaku
    Dim xTouNyukoAmount
    Dim xTouAvarageTanka
    Dim xTouTanaAmount
    Dim xYokuNyukoKingaku
    Dim xYokuNyukoAmount
    Dim xYokuAvarageTanka
    Dim xTempYM
    
    afInsertWork_UpdateTanka_MeisaiSearch = False
    
    If apobjZaikoCtl.intTankaCalcKubun = P_CON_TANKA_CALC_KUBUN_MASTER_TANKA Then
        afInsertWork_UpdateTanka_MeisaiSearch = True
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸単価] = ISNULL(TMP.棚卸単価, [WG_棚卸入力2015].[棚卸単価])"
    xSql = xSql & " FROM ("
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[企業食材CD]"
    Select Case apobjZaikoCtl.intTankaCalcKubun
    Case P_CON_TANKA_CALC_KUBUN_LAST_SHIIRE_TANKA
        '最終仕入単価
        Select Case apobjZaikoCtl.intTankaCalcKubunBT
        Case P_CON_TANKA_CALC_KUBUN_BT_BUMON
            xSql = xSql & ",CASE WHEN [年月] = ? THEN [当月末最終仕入単価] ELSE [翌月末最終仕入単価] END AS 棚卸単価"
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
        Case P_CON_TANKA_CALC_KUBUN_BT_TENPO
            xSql = xSql & ",CASE WHEN [年月] = ? THEN MAX([当月末最終仕入単価]) ELSE MAX([翌月末最終仕入単価]) END AS 棚卸単価"
            Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
        End Select
    Case P_CON_TANKA_CALC_KUBUN_AVERAGE_TANKA
        '月別総平均単価
        '★「棚卸単価の計算方法.xlsx」を参照★
        '★かなりややこしいのでVBScript変数に入れた後、SQL組み立て★
        '★最後には、xTouAvarageTanka（月別総平均単価(当月)）or xYokuAvarageTanka（月別総平均単価(翌月)） ★
        If Not afGetTenpoKubun(aplngKigyo, apintTenpoCd, xTenpoKubun) Then
            apintResultCode = cfIIf(apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL, G_CON_RESULT_CODE_NG, apintResultCode)
            Set xParameterList = Nothing
            Exit Function
        End If
        Select Case apobjZaikoCtl.intTankaCalcKubunBT
        Case P_CON_TANKA_CALC_KUBUN_BT_BUMON
            If xTenpoKubun = 2 Then
                '当月入庫数・当月入庫金額・翌月入庫数・翌月入庫金額（店舗区分：配送部門）
                xTouNyukoAmount = "[当月仕入入庫数]+[当月生産入庫数]"
                xTouNyukoKingaku = "[当月仕入入庫金額]+[当月生産入庫金額]"
                xYokuNyukoAmount = "[翌月仕入入庫数]+[翌月生産入庫数]"
                xYokuNyukoKingaku = "[翌月仕入入庫金額]+[翌月生産入庫金額]"
            Else
                '当月入庫数・当月入庫金額・翌月入庫数・翌月入庫金額（店舗区分：本部/店舗）
                xTouNyukoAmount = "[当月仕入入庫数]+[当月本部移動入庫数]+[当月移動入庫数]+[当月生産入庫数]-[当月移動出庫数]"
                xTouNyukoKingaku = "[当月仕入入庫金額]+[当月本部移動入庫金額]+[当月移動入庫金額]+[当月生産入庫金額]-[当月移動出庫金額]"
                xYokuNyukoAmount = "[翌月仕入入庫数]+[翌月本部移動入庫数]+[翌月移動入庫数]+[翌月生産入庫数]-[翌月移動出庫数]"
                xYokuNyukoKingaku = "[翌月仕入入庫金額]+[翌月本部移動入庫金額]+[翌月移動入庫金額]+[翌月生産入庫金額]-[翌月移動出庫金額]"
            End If
            '当月末棚卸数
            xTouTanaAmount = "([前月末棚卸数]+[当月仕入入庫数]+[当月本部移動入庫数]+[当月移動入庫数]+[当月生産入庫数])" & _
                            "-([当月移動出庫数]+[当月売上出庫数]+[当月入力出庫数]+[当月ﾒﾆｭｰ廃棄数]+[当月食材廃棄数]+[当月棚卸出庫数]+[当月生産出庫数])"
            
            '月別総平均単価(当月) ＝ (前月末棚卸金額 ＋ 当月入庫金額) / (前月末棚卸数 ＋ 当月入庫数)
            '                     OR 前月末月別総平均単価
            xTouAvarageTanka = "CASE" & _
                              " WHEN " & xTouNyukoAmount & " > 0 AND " & xTouNyukoKingaku & " > 0" & _
                              " THEN ROUND(((CASE WHEN [前月末棚卸金額] < 0 THEN 0 ELSE [前月末棚卸金額] END) + " & xTouNyukoKingaku & ")" & _
                              " / NULLIF((CASE WHEN [前月末棚卸数] < 0 THEN 0 ELSE [前月末棚卸数] END) + " & xTouNyukoAmount & ", 0), 2)" & _
                              " ELSE [前月末月別総平均単価]" & _
                              " END"
            '月別総平均単価(翌月) ＝ (ROUND(月別総平均単価(当月) * 当月末棚卸数,0) ＋ 翌月入庫金額) / (当月末棚卸数 ＋ 翌月入庫数)
            '                     OR (ROUND(前月末月別総平均単価 * 当月末棚卸数,0) ＋ 翌月入庫金額) / (当月末棚卸数 ＋ 翌月入庫数)
            '                     OR (前月末棚卸金額 ＋ 当月入庫金額) / (前月末棚卸数 ＋ 当月入庫数)
            '                     OR 前月末月別総平均単価
            xYokuAvarageTanka = "CASE" & _
                               " WHEN " & xTouNyukoAmount & " > 0 AND " & xTouNyukoKingaku & " > 0 AND " & xYokuNyukoAmount & " > 0 AND " & xYokuNyukoKingaku & " > 0" & _
                               " THEN ROUND((ROUND(ROUND(((CASE WHEN [前月末棚卸金額] < 0 THEN 0 ELSE [前月末棚卸金額] END) + " & xTouNyukoKingaku & ")" & _
                               " / NULLIF((CASE WHEN [前月末棚卸数] < 0 THEN 0 ELSE [前月末棚卸数] END) + " & xTouNyukoAmount & ", 0), 2) * (" & xTouTanaAmount & "), 0) + " & xYokuNyukoKingaku & ")" & _
                               " / NULLIF(" & xTouTanaAmount & " + " & xYokuNyukoAmount & ", 0), 2)" & _
                               " WHEN (" & xTouNyukoAmount & " <= 0 OR " & xTouNyukoKingaku & " <= 0) AND " & xYokuNyukoAmount & " > 0 AND " & xYokuNyukoKingaku & " > 0" & _
                               " THEN ROUND((ROUND([前月末月別総平均単価] * (" & xTouTanaAmount & "), 0) + " & xYokuNyukoKingaku & ")" & _
                               " / NULLIF(" & xTouTanaAmount & " + " & xYokuNyukoAmount & ", 0), 2)" & _
                               " WHEN " & xTouNyukoAmount & " > 0 AND " & xTouNyukoKingaku & " > 0 AND (" & xYokuNyukoAmount & " <= 0 OR " & xYokuNyukoKingaku & " <= 0)" & _
                               " THEN ROUND(((CASE WHEN [前月末棚卸金額] < 0 THEN 0 ELSE [前月末棚卸金額] END) + " & xTouNyukoKingaku & ")" & _
                               " / NULLIF((CASE WHEN [前月末棚卸数] < 0 THEN 0 ELSE [前月末棚卸数] END) + " & xTouNyukoAmount & ", 0), 2)" & _
                               " ELSE [前月末月別総平均単価]" & _
                               " END"
        Case P_CON_TANKA_CALC_KUBUN_BT_TENPO
            If xTenpoKubun = 2 Then
                '当月入庫数・当月入庫金額・翌月入庫数・翌月入庫金額（店舗区分：配送部門）
                xTouNyukoAmount = "SUM([当月仕入入庫数]+[当月生産入庫数])"
                xTouNyukoKingaku = "SUM([当月仕入入庫金額]+[当月生産入庫金額])"
                xYokuNyukoAmount = "SUM([翌月仕入入庫数]+[翌月生産入庫数])"
                xYokuNyukoKingaku = "SUM([翌月仕入入庫金額]+[翌月生産入庫金額])"
            Else
                '当月入庫数・当月入庫金額・翌月入庫数・翌月入庫金額（店舗区分：本部/店舗）
                xTouNyukoAmount = "SUM([当月仕入入庫数]+[当月本部移動入庫数]+[当月移動入庫数]+[当月生産入庫数]-[当月移動出庫数])"
                xTouNyukoKingaku = "SUM([当月仕入入庫金額]+[当月本部移動入庫金額]+[当月移動入庫金額]+[当月生産入庫金額]-[当月移動出庫金額])"
                xYokuNyukoAmount = "SUM([翌月仕入入庫数]+[翌月本部移動入庫数]+[翌月移動入庫数]+[翌月生産入庫数]-[翌月移動出庫数])"
                xYokuNyukoKingaku = "SUM([翌月仕入入庫金額]+[翌月本部移動入庫金額]+[翌月移動入庫金額]+[翌月生産入庫金額]-[翌月移動出庫金額])"
            End If
            '当月末棚卸数
            xTouTanaAmount = "SUM([前月末棚卸数]+[当月仕入入庫数]+[当月本部移動入庫数]+[当月移動入庫数]+[当月生産入庫数])" & _
                            "-SUM([当月移動出庫数]+[当月売上出庫数]+[当月入力出庫数]+[当月ﾒﾆｭｰ廃棄数]+[当月食材廃棄数]+[当月棚卸出庫数]+[当月生産出庫数])"
            
            '月別総平均単価(当月) ＝ (前月末棚卸金額 ＋ 当月入庫金額) / (前月末棚卸数 ＋ 当月入庫数)
            '                     OR 前月末月別総平均単価
            xTouAvarageTanka = "CASE" & _
                              " WHEN " & xTouNyukoAmount & " > 0 AND " & xTouNyukoKingaku & " > 0" & _
                              " THEN ROUND((SUM(CASE WHEN [前月末棚卸金額] < 0 THEN 0 ELSE [前月末棚卸金額] END) + " & xTouNyukoKingaku & ")" & _
                              " / NULLIF(SUM(CASE WHEN [前月末棚卸数] < 0 THEN 0 ELSE [前月末棚卸数] END) + " & xTouNyukoAmount & ", 0), 2)" & _
                              " WHEN MAX([前月末月別総平均単価]) = MIN([前月末月別総平均単価])" & _
                              " THEN MAX([前月末月別総平均単価])" & _
                              " WHEN SUM([前月末棚卸金額]) >= 0 AND SUM([前月末棚卸数]) > 0" & _
                              " THEN SUM([前月末棚卸金額]) / SUM([前月末棚卸数])" & _
                              " ELSE MAX([前月末月別総平均単価])" & _
                              " END"
            '月別総平均単価(翌月) ＝ (ROUND(月別総平均単価(当月) * 当月末棚卸数,0) ＋ 翌月入庫金額) / (当月末棚卸数 ＋ 翌月入庫数)
            '                     OR (ROUND(前月末月別総平均単価 * 当月末棚卸数,0) ＋ 翌月入庫金額) / (当月末棚卸数 ＋ 翌月入庫数)
            '                     OR (前月末棚卸金額 ＋ 当月入庫金額) / (前月末棚卸数 ＋ 当月入庫数)
            '                     OR 前月末月別総平均単価
            xYokuAvarageTanka = "CASE" & _
                               " WHEN " & xYokuNyukoAmount & " > 0 AND " & xYokuNyukoKingaku & " > 0" & _
                               " THEN ROUND((ROUND((" & xTouAvarageTanka & ") * (" & xTouTanaAmount & "), 0) + " & xYokuNyukoKingaku & ")" & _
                               " / NULLIF(" & xTouTanaAmount & " + " & xYokuNyukoAmount & ", 0), 2)" & _
                               " ELSE (" & xTouAvarageTanka & ")" & _
                               " END"
        End Select
        xSql = xSql & ",NULLIF(CASE WHEN [年月] = ? THEN " & xTouAvarageTanka & " ELSE " & xYokuAvarageTanka & " END, 0) AS 棚卸単価"
        Call xParameterList.AddVarchar(apstrTanaoroshiGatsudo, 7)   '年月:Varchar(7)
    End Select
    xSql = xSql & " FROM [G_在庫F] WITH(NOLOCK, INDEX(PK_G_在庫F))"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [G_在庫F].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = [G_在庫F].[店舗CD]"
    If apobjZaikoCtl.intTankaCalcKubunBT = P_CON_TANKA_CALC_KUBUN_BT_BUMON Then
        xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = [G_在庫F].[部門CD]"
    End If
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [G_在庫F].[企業食材CD]"
    xSql = xSql & ")"
    If apobjZaikoCtl.intTankaCalcMonth > 0 Then
        '引き継ぎ期間を超えていたら、G_在庫Fからデータ取得しない
        xTempYM = Left(cfFormatDateYMD(DateAdd("m", 1 - apobjZaikoCtl.intTankaCalcMonth, apstrTanaoroshiGatsudo)), 7)
        xSql = xSql & " AND [年月] >= ?"
        Call xParameterList.AddVarchar(xTempYM, 7)  '年月:Varchar(7)
    End If
    If apobjZaikoCtl.intTankaCalcKubunBT = P_CON_TANKA_CALC_KUBUN_BT_TENPO Then
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [企業CD]"
        xSql = xSql & ",[企業食材CD]"
        xSql = xSql & ",[年月]"
    End If
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    If apobjZaikoCtl.intTankaCalcKubun_Han = P_CON_TANKA_CALC_KUBUN_HAN_MASTER Then
        '半製品の単価計算区分が"マスタ単価"の場合、半製品は単価更新の対象外とする
        xSql = xSql & " AND [WG_棚卸入力2015].[半製品区分] = 0"
    End If
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateTanka_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateTanka_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateTanka_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afInsertWork_UpdateTanka_MeisaiSearch = True
    
End Function


Function afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch
'*  機能概要    : ワークテーブルの棚卸後入庫数、棚卸後出庫数の導出項目UPDATE
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 15.11.30 検索実行にてタイムアウトになる不具合対応
'*              :              (G_振替F(元・先)のみ#tempを使用) by tamura
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)、tempテーブル使用追加、処理分割対応 by tamura
'*              : Rev 16.2.29  棚卸後振替入庫数量に正しく値が入らないバグ対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 19.7.9   No.19_014 棚棚卸入力Ｗボタン「部門＝未設定」時の仕様の件(s-963) by tamura
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    '◆ワークデーブル[WG_棚卸入力2015]更新    
    '◆仕入
    xSql = xSql & " "
    '◆SQL文（一時テーブルに仕入伝票HF、MFのデータを登録）
    xSql = xSql & "SELECT [S_仕入伝票HF].企業CD"
    xSql = xSql & "     , [S_仕入伝票HF].店舗CD"
    If apblnBumonIsSelected Then
    xSql = xSql & "     , [S_仕入伝票HF].部門CD"
    End if
    xSql = xSql & "     , [S_仕入伝票MF].[企業食材CD]"
    xSql = xSql & "     , SUM([S_仕入伝票MF].[仕入数量] * (CASE [S_仕入伝票HF].[伝票区分] WHEN 1 THEN -1 ELSE 1 END)) AS 棚卸後仕入数量"
    xSql = xSql & "  INTO #temp_tgf200_Shiire "
    xSql = xSql & "  FROM [S_仕入伝票HF] WITH (NOLOCK, INDEX (IDX_S_仕入伝票HF8)) "
    xSql = xSql & "  LEFT JOIN [S_仕入伝票MF] WITH(NOLOCK)"
    xSql = xSql & "    ON [S_仕入伝票MF].[企業CD] = [S_仕入伝票HF].[企業CD]"
    xSql = xSql & "   AND [S_仕入伝票MF].[企業伝票番号] = [S_仕入伝票HF].[企業伝票番号]"
    xSql = xSql & " WHERE [S_仕入伝票HF].企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & "   AND [S_仕入伝票HF].店舗CD = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    xSql = xSql & "   AND [S_仕入伝票HF].[精算仕入日] > ?"
    xSql = xSql & "   AND [S_仕入伝票HF].[精算仕入日] <= ?"
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '精算仕入日:Varchar(10) ※前回棚卸日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '精算仕入日:Varchar(10) ※棚卸実施日
    xSql = xSql & "   AND [S_仕入伝票HF].[伝票区分] <> 2" '0:仕入または1:返品
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        '経費科目を在庫計上しない場合、「[M_科目].[経費区分] <> 1」とする。
        xSql = xSql & "   AND EXISTS "
        xSql = xSql & "       (SELECT *"
        xSql = xSql & "          FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & "         WHERE [M_科目].[企業CD] = [S_仕入伝票HF].[企業CD]"
        xSql = xSql & "           AND [M_科目].[科目CD] = [S_仕入伝票HF].[科目CD]"
        xSql = xSql & "           AND [M_科目].[経費区分] <> 1"
        xSql = xSql & "       )"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & "       [S_仕入伝票HF].[企業CD]"
    xSql = xSql & "     , [S_仕入伝票HF].[店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & "     , [S_仕入伝票HF].[部門CD]"
    End if
    xSql = xSql & "     , [S_仕入伝票MF].[企業食材CD]"
    xSql = xSql & ";"
    xSql = xSql & "UPDATE [WG_棚卸入力2015]"
    xSql = xSql & "   SET [棚卸後仕入数量] = TMP.棚卸後仕入数量"
    xSql = xSql & "  FROM #temp_tgf200_Shiire TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & "   AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & "   AND TMP.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & "   AND TMP.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & "   AND TMP.[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & "   AND TMP.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:shiire")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:shiire", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:shiire(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
        apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    
    xParameterList.Clear
        
    '◆振替入庫
    xSql = " "
    '◆G_振替F(振替先 棚卸後振替入庫) 一時テーブル
    xSql = xSql & " SELECT * INTO #temp_tgf200_FurikaeSakiF FROM  "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [G_振替F].[企業CD]"
    xSql = xSql & ",[G_振替F].[振替先店舗CD]"
    xSql = xSql & ",[G_振替F].[振替先部門CD]"
    xSql = xSql & ",[G_振替F].[企業食材CD]"
    xSql = xSql & ",[G_振替F].[振替数量]"
    xSql = xSql & " FROM [G_振替F] WITH(NOLOCK, INDEX(IDX_G_振替F2))"
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        xSql = xSql & " LEFT JOIN [S_振替伝票HF]"
        xSql = xSql & " ON [S_振替伝票HF].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [S_振替伝票HF].[振替伝票番号] = [G_振替F].[振替伝票番号]"
    End If
    '■■(開始)■■
    xSql = xSql & " WHERE [G_振替F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [G_振替F].[振替先店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    '■■(終了)■■
    xSql = xSql & " AND [G_振替F].[振替日] > ?"
    xSql = xSql & " AND [G_振替F].[振替日] <= ?"
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '振替日:Varchar(10) ※前回棚卸日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '振替日:Varchar(10) ※棚卸実施日
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        '経費科目を在庫計上しない場合、「[M_科目].[経費区分] <> 1」とする。
        'ただし、科目CDは「ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD])」が０の場合、科目変換を行う。
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " WHERE [M_科目].[経費区分] <> 1"
        xSql = xSql & " AND ((ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD]) > 0"
        xSql = xSql & " AND [M_科目].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD])"
        xSql = xSql & ")"
        xSql = xSql & " OR (ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD]) = 0"
        xSql = xSql & " AND EXISTS"
        xSql = xSql & "(SELECT * FROM [M_企業食材] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換1 WITH(NOLOCK)"
        xSql = xSql & " ON 変換1.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換1.[店舗CD] = [G_振替F].[振替先店舗CD]"
        xSql = xSql & " AND 変換1.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換1.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換1.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換2 WITH(NOLOCK)"
        xSql = xSql & " ON 変換2.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換2.[店舗CD] = [G_振替F].[振替先店舗CD]"
        xSql = xSql & " AND 変換2.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換2.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換2.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換3 WITH(NOLOCK)"
        xSql = xSql & " ON 変換3.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換3.[店舗CD] = 0"
        xSql = xSql & " AND 変換3.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換3.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換3.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換4 WITH(NOLOCK)"
        xSql = xSql & " ON 変換4.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換4.[店舗CD] = 0"
        xSql = xSql & " AND 変換4.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換4.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換4.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
        xSql = xSql & " ON [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " WHERE [M_企業食材].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_企業食材].[企業食材CD] = [G_振替F].[企業食材CD]"
        xSql = xSql & " AND [M_科目].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL(変換1.[変換後科目CD],ISNULL(変換2.[変換後科目CD],ISNULL(変換3.[変換後科目CD],ISNULL(変換4.[変換後科目CD],[M_大分類].[科目CD]))))"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    xSql = xSql & "  AND EXISTS  "
    xSql = xSql & " (SELECT * FROM [WG_棚卸入力2015] WITH(NOLOCK) "
    xSql = xSql & "  WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & "  AND [G_振替F].[企業CD] = [WG_棚卸入力2015].[企業CD] "
    xSql = xSql & "  AND [G_振替F].[振替先店舗CD] = [WG_棚卸入力2015].[店舗CD] "
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_振替F].[振替先部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & "  AND [G_振替F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD] "
    xSql = xSql & " ) "
    xSql = xSql & " ) AS TMP_SAKITABLE "
    xSql = xSql & " ; "

    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸後振替入庫数量] = TMP.棚卸後振替入庫数量"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",棚卸後振替入庫.振替数量 AS 棚卸後振替入庫数量"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[振替先店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[振替先部門CD]"
    End If
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",ISNULL(SUM([振替数量]), 0) AS 振替数量"
    xSql = xSql & " FROM #temp_tgf200_FurikaeSakiF "
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[振替先店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[振替先部門CD]"
    End If
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ") AS 棚卸後振替入庫"
    xSql = xSql & " ON 棚卸後振替入庫.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 棚卸後振替入庫.[振替先店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND 棚卸後振替入庫.[振替先部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND 棚卸後振替入庫.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)   
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:furikaenyuko")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:furikaenyuko", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:furikaenyuko(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
        apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear
        
    '◆生産入庫
    xSql = " "
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸後生産入庫数量] = TMP.棚卸後生産入庫数量"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",棚卸後生産入庫.入庫数量 AS 棚卸後生産入庫数量"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [G_生産入庫F].[企業CD]"
    xSql = xSql & ",[G_生産入庫F].[店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[G_生産入庫F].[部門CD]"
    End if
    xSql = xSql & ",[G_生産入庫F].[企業食材CD]"
    xSql = xSql & ",ISNULL(SUM([G_生産入庫F].[入庫数量]), 0) AS 入庫数量"
    xSql = xSql & " FROM [G_生産入庫F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_生産入庫F].[生産日] > ?"
    xSql = xSql & " AND [G_生産入庫F].[生産日] <= ?"
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '年月日:Varchar(10) ※前回棚卸日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [G_生産入庫F].[企業CD]"
    xSql = xSql & ",[G_生産入庫F].[店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[G_生産入庫F].[部門CD]"
    End if
    xSql = xSql & ",[G_生産入庫F].[企業食材CD]"
    xSql = xSql & ") AS 棚卸後生産入庫"
    xSql = xSql & " ON 棚卸後生産入庫.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 棚卸後生産入庫.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND 棚卸後生産入庫.[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND 棚卸後生産入庫.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:seisannyuko")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:seisannyuko", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:seisannyuko(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
        apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear
        
    '◆振替出庫
    xSql = " "
    '◆G_振替F(振替元 棚卸後振替出庫)一時テーブル
    xSql = xSql & " SELECT * INTO #temp_tgf200_FurikaeMotoF FROM  "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [G_振替F].[企業CD]"
    xSql = xSql & ",[G_振替F].[振替元店舗CD]"
    xSql = xSql & ",[G_振替F].[振替元部門CD]"
    xSql = xSql & ",[G_振替F].[企業食材CD]"
    xSql = xSql & ",[G_振替F].[振替数量]"
    xSql = xSql & " FROM [G_振替F] WITH(NOLOCK, INDEX(IDX_G_振替F1))"
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        xSql = xSql & " LEFT JOIN [S_振替伝票HF] WITH(NOLOCK, INDEX(IDX_S_振替伝票HF1))"
        xSql = xSql & " ON [S_振替伝票HF].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [S_振替伝票HF].[振替伝票番号] = [G_振替F].[振替伝票番号]"
    End If
    '■■(開始)■■
    xSql = xSql & " WHERE [G_振替F].[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [G_振替F].[振替元店舗CD] = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    '■■(終了)■■
    xSql = xSql & " AND [G_振替F].[振替日] > ?"
    xSql = xSql & " AND [G_振替F].[振替日] <= ?"
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '年月日:Varchar(10) ※前回棚卸日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        '経費科目を在庫計上しない場合、「[M_科目].[経費区分] <> 1」とする。
        'ただし、科目CDは「ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD])」が０の場合、科目変換を行う。
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " WHERE [M_科目].[経費区分] <> 1"
        xSql = xSql & " AND ((ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD]) > 0"
        xSql = xSql & " AND [M_科目].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD])"
        xSql = xSql & ")"
        xSql = xSql & " OR (ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD]) = 0"
        xSql = xSql & " AND EXISTS"
        xSql = xSql & "(SELECT * FROM [M_企業食材] WITH(NOLOCK, INDEX(IDX_M_企業食材1))"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換1 WITH(NOLOCK)"
        xSql = xSql & " ON 変換1.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換1.[店舗CD] = [G_振替F].[振替元店舗CD]"
        xSql = xSql & " AND 変換1.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換1.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換1.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換2 WITH(NOLOCK)"
        xSql = xSql & " ON 変換2.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換2.[店舗CD] = [G_振替F].[振替元店舗CD]"
        xSql = xSql & " AND 変換2.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換2.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換2.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換3 WITH(NOLOCK)"
        xSql = xSql & " ON 変換3.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換3.[店舗CD] = 0"
        xSql = xSql & " AND 変換3.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換3.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換3.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換4 WITH(NOLOCK)"
        xSql = xSql & " ON 変換4.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換4.[店舗CD] = 0"
        xSql = xSql & " AND 変換4.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換4.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換4.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK, INDEX(IDX_M_大分類2))"
        xSql = xSql & " ON [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " WHERE [M_企業食材].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_企業食材].[企業食材CD] = [G_振替F].[企業食材CD]"
        xSql = xSql & " AND [M_科目].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL(変換1.[変換後科目CD],ISNULL(変換2.[変換後科目CD],ISNULL(変換3.[変換後科目CD],ISNULL(変換4.[変換後科目CD],[M_大分類].[科目CD]))))"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    xSql = xSql & "  AND EXISTS  "
    xSql = xSql & " (SELECT * FROM [WG_棚卸入力2015] WITH(NOLOCK) "
    xSql = xSql & "  WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & "  AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & "  AND [G_振替F].[企業CD] = [WG_棚卸入力2015].[企業CD] "
    xSql = xSql & "  AND [G_振替F].[振替元店舗CD] = [WG_棚卸入力2015].[店舗CD] "
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_振替F].[振替元部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & "  AND [G_振替F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD] "
    xSql = xSql & " ) "
    xSql = xSql & " ) AS TMP_MOTOTABLE "
    xSql = xSql & " ; "

    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸後振替出庫数量] = TMP.棚卸後振替出庫数量"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",棚卸後振替出庫.振替数量 AS 棚卸後振替出庫数量"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[振替元店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[振替元部門CD]"
    End if
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",ISNULL(SUM([振替数量]), 0) AS 振替数量"
    xSql = xSql & " FROM #temp_tgf200_FurikaeMotoF "
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[振替元店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[振替元部門CD]"
    End if
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ") AS 棚卸後振替出庫"
    xSql = xSql & " ON 棚卸後振替出庫.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 棚卸後振替出庫.[振替元店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND 棚卸後振替出庫.[振替元部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND 棚卸後振替出庫.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:furikaesyuko")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:furikaesyuko", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:furikaesyuko(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
        apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear
        
    '◆廃棄
    xSql = " "
    xSql = xSql & " SELECT "
    xSql = xSql & "  [G_食材廃棄F].[企業CD]"
    xSql = xSql & ", [G_食材廃棄F].[店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ", [G_食材廃棄F].[部門CD]"
    End if
    xSql = xSql & ", [G_食材廃棄F].[企業食材CD]"
    xSql = xSql & ", SUM([G_食材廃棄F].[廃棄数量]) AS 廃棄数量"
    xSql = xSql & " INTO #temp_tgf200_Haiki "
    xSql = xSql & " FROM [G_食材廃棄F] WITH (NOLOCK) "
    xSql = xSql & " WHERE [G_食材廃棄F].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & " AND   [G_食材廃棄F].[店舗CD] = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_食材廃棄F].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [G_食材廃棄F].[廃棄日] > ?"
    xSql = xSql & " AND [G_食材廃棄F].[廃棄日] <= ?"
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '廃棄日:Varchar(10) ※前回棚卸日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '廃棄日:Varchar(10) ※棚卸実施日
    xSql = xSql & " GROUP BY"
    xSql = xSql & "  [G_食材廃棄F].[企業CD]"
    xSql = xSql & ", [G_食材廃棄F].[店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ", [G_食材廃棄F].[部門CD]"
    End if
    xSql = xSql & ", [G_食材廃棄F].[企業食材CD]"
    xSql = xSql & ";"
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸後廃棄数量] = TMP.棚卸後廃棄数量"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",棚卸後廃棄.廃棄数量 AS 棚卸後廃棄数量"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN #temp_tgf200_Haiki AS 棚卸後廃棄"
    xSql = xSql & " ON 棚卸後廃棄.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 棚卸後廃棄.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND 棚卸後廃棄.[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND 棚卸後廃棄.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:haiki")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:haiki", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:haiki(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
        apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    xParameterList.Clear
        
    '◆出庫
    xSql = " "
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [棚卸後出庫数量] = TMP.棚卸後出庫数量"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",棚卸後出庫.出庫数量 AS 棚卸後出庫数量"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [G_出庫F].[企業CD]"
    xSql = xSql & ",[G_出庫F].[店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[G_出庫F].[部門CD]"
    End if
    xSql = xSql & ",[G_出庫F].[企業食材CD]"
    xSql = xSql & ",ISNULL(SUM([G_出庫F].[出庫数量]), 0) AS 出庫数量"
    xSql = xSql & " FROM [G_出庫F] WITH(NOLOCK)"
    xSql = xSql & " WHERE [G_出庫F].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & " AND   [G_出庫F].[店舗CD] = ? "
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_出庫F].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [G_出庫F].[出庫日] > ?"
    xSql = xSql & " AND [G_出庫F].[出庫日] <= ?"
    Call xParameterList.AddVarchar(apdateZenTanaoroshiDate, 10) '年月日:Varchar(10) ※前回棚卸日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [G_出庫F].[企業CD]"
    xSql = xSql & ",[G_出庫F].[店舗CD]"
    If apblnBumonIsSelected Then
    xSql = xSql & ",[G_出庫F].[部門CD]"
    End if
    xSql = xSql & ",[G_出庫F].[企業食材CD]"
    xSql = xSql & ") AS 棚卸後出庫"
    xSql = xSql & " ON 棚卸後出庫.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND 棚卸後出庫.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND 棚卸後出庫.[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND 棚卸後出庫.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = TMP.[AspitID]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:syuko")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:syuko", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch:syuko(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
        apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    
    Set xParameterList = Nothing
    
    afInsertWork_UpdateAmounts_InsertShokuzai_MeisaiSearch = True
    
End Function


Function afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch
'*  機能概要    : ワークテーブルの理論在庫数の導出項目UPDATE（振替出庫数）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [G_振替F]の振替元データから振替数量を取得
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 15.12.3  検索実行にてタイムアウトになる不具合対応(検索実行時 G_振替Fにインデックスを指定) by tamura
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3 DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    
    afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [振替出庫数] = TMP.振替出庫数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",ISNULL(SUM([G_振替F].[振替数量]), 0) AS 振替出庫数"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [G_振替F] WITH (NOLOCK INDEX (IDX_G_振替F1))  "
    xSql = xSql & " ON [G_振替F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_振替F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [G_振替F].[振替元店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_振替F].[振替元部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND [G_振替F].[振替日] > [WG_棚卸入力2015].[直近棚卸日]"
    xSql = xSql & " AND [G_振替F].[振替日] <= [WG_棚卸入力2015].[年月日]"
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        xSql = xSql & " LEFT JOIN [S_振替伝票HF] WITH(NOLOCK, INDEX(IDX_S_振替伝票HF1))"
        xSql = xSql & " ON [S_振替伝票HF].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [S_振替伝票HF].[振替伝票番号] = [G_振替F].[振替伝票番号]"
    End If
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        '経費科目を在庫計上しない場合、「[M_科目].[経費区分] <> 1」とする。
        'ただし、科目CDは「ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD])」が０の場合、科目変換を行う。
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " WHERE [M_科目].[経費区分] <> 1"
        xSql = xSql & " AND ((ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD]) > 0"
        xSql = xSql & " AND [M_科目].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD])"
        xSql = xSql & ")"
        xSql = xSql & " OR (ISNULL([S_振替伝票HF].[振替元科目CD], [G_振替F].[科目CD]) = 0"
        xSql = xSql & " AND EXISTS"
        xSql = xSql & "(SELECT * FROM [M_企業食材] WITH(NOLOCK, INDEX(IDX_M_企業食材1))"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換1 WITH(NOLOCK)"
        xSql = xSql & " ON 変換1.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換1.[店舗CD] = [G_振替F].[振替元店舗CD]"
        xSql = xSql & " AND 変換1.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換1.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換1.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換2 WITH(NOLOCK)"
        xSql = xSql & " ON 変換2.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換2.[店舗CD] = [G_振替F].[振替元店舗CD]"
        xSql = xSql & " AND 変換2.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換2.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換2.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換3 WITH(NOLOCK)"
        xSql = xSql & " ON 変換3.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換3.[店舗CD] = 0"
        xSql = xSql & " AND 変換3.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換3.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換3.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換4 WITH(NOLOCK)"
        xSql = xSql & " ON 変換4.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換4.[店舗CD] = 0"
        xSql = xSql & " AND 変換4.[部門CD] = [G_振替F].[振替元部門CD]"
        xSql = xSql & " AND 変換4.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換4.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK, INDEX(IDX_M_大分類2))"
        xSql = xSql & " ON [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " WHERE [M_企業食材].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_企業食材].[企業食材CD] = [G_振替F].[企業食材CD]"
        xSql = xSql & " AND [M_科目].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL(変換1.[変換後科目CD],ISNULL(変換2.[変換後科目CD],ISNULL(変換3.[変換後科目CD],ISNULL(変換4.[変換後科目CD],[M_大分類].[科目CD]))))"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afInsertWork_UpdateFurikaeShukkoAmount_MeisaiSearch = True
    
End Function

Function afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch
'*  機能概要    : ワークテーブルの理論在庫数の導出項目UPDATE（振替入庫数）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [G_振替F]の振替先データから振替数量を取得
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 15.12.3  検索実行にてタイムアウトになる不具合対応(検索実行時 G_振替Fにインデックスを指定) by tamura
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    
    afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [振替入庫数] = TMP.振替入庫数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",ISNULL(SUM([G_振替F].[振替数量]), 0) AS 振替入庫数"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [G_振替F] WITH (NOLOCK INDEX (IDX_G_振替F2)) "
    xSql = xSql & " ON [G_振替F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_振替F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [G_振替F].[振替先店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_振替F].[振替先部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND [G_振替F].[振替日] > [WG_棚卸入力2015].[直近棚卸日]"
    xSql = xSql & " AND [G_振替F].[振替日] <= [WG_棚卸入力2015].[年月日]"
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        xSql = xSql & " LEFT JOIN [S_振替伝票HF] WITH(NOLOCK)"
        xSql = xSql & " ON [S_振替伝票HF].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [S_振替伝票HF].[振替伝票番号] = [G_振替F].[振替伝票番号]"
    End If
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        '経費科目を在庫計上しない場合、「[M_科目].[経費区分] <> 1」とする。
        'ただし、科目CDは「ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD])」が０の場合、科目変換を行う。
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " WHERE [M_科目].[経費区分] <> 1"
        xSql = xSql & " AND ((ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD]) > 0"
        xSql = xSql & " AND [M_科目].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD])"
        xSql = xSql & ")"
        xSql = xSql & " OR (ISNULL([S_振替伝票HF].[振替先科目CD], [G_振替F].[科目CD]) = 0"
        xSql = xSql & " AND EXISTS"
        xSql = xSql & "(SELECT * FROM [M_企業食材] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換1 WITH(NOLOCK)"
        xSql = xSql & " ON 変換1.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換1.[店舗CD] = [G_振替F].[振替先店舗CD]"
        xSql = xSql & " AND 変換1.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換1.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換1.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換2 WITH(NOLOCK)"
        xSql = xSql & " ON 変換2.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換2.[店舗CD] = [G_振替F].[振替先店舗CD]"
        xSql = xSql & " AND 変換2.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換2.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換2.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換3 WITH(NOLOCK)"
        xSql = xSql & " ON 変換3.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換3.[店舗CD] = 0"
        xSql = xSql & " AND 変換3.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換3.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換3.[中分類CD] = [M_企業食材].[中分類CD]"
        xSql = xSql & " LEFT JOIN [M_科目変換設定] AS 変換4 WITH(NOLOCK)"
        xSql = xSql & " ON 変換4.[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND 変換4.[店舗CD] = 0"
        xSql = xSql & " AND 変換4.[部門CD] = [G_振替F].[振替先部門CD]"
        xSql = xSql & " AND 変換4.[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " AND 変換4.[中分類CD] = 0"
        xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
        xSql = xSql & " ON [M_大分類].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_大分類].[大分類CD] = [M_企業食材].[大分類CD]"
        xSql = xSql & " WHERE [M_企業食材].[企業CD] = [G_振替F].[企業CD]"
        xSql = xSql & " AND [M_企業食材].[企業食材CD] = [G_振替F].[企業食材CD]"
        xSql = xSql & " AND [M_科目].[企業CD] = [M_企業食材].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = ISNULL(変換1.[変換後科目CD],ISNULL(変換2.[変換後科目CD],ISNULL(変換3.[変換後科目CD],ISNULL(変換4.[変換後科目CD],[M_大分類].[科目CD]))))"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
        xSql = xSql & ")"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = TMP.[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afInsertWork_UpdateFurikaeNyukoAmount_MeisaiSearch = True
    
End Function

Function afInsertWork_UpdateShiireAmount_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateShiireAmount_MeisaiSearch
'*  機能概要    : ワークテーブルの理論在庫数の導出項目UPDATE（仕入入庫数）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 仕入伝票から仕入数量を取得
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.8.11  検索実行にてタイムアウトになる不具合対応 by 高木
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)、tempテーブル使用追加対応 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    Dim xTempTableName
    
    afInsertWork_UpdateShiireAmount_MeisaiSearch = False
    
    xTempTableName = "#temp_tgf200_Shiire"

    Set xParameterList = New ParameterList
    'SQL文（一時テーブルに仕入伝票HFのデータを登録）
    xSql = ""
    xSql = xSql & "SELECT tmp.* INTO " & xTempTableName
    xSql = xSql & " FROM ("
    xSql = xSql & "     SELECT "
    xSql = xSql & "         [S_仕入伝票HF].企業CD "
    xSql = xSql & "       , [S_仕入伝票HF].企業伝票番号 "
    xSql = xSql & "       , [S_仕入伝票HF].店舗CD "
    xSql = xSql & "       , [S_仕入伝票HF].部門CD "
    xSql = xSql & "       , [S_仕入伝票HF].伝票区分 "
    xSql = xSql & "       , [S_仕入伝票HF].精算仕入日 "
    xSql = xSql & "       , [S_仕入伝票HF].科目CD  "
    xSql = xSql & "       , [S_仕入伝票MF].企業食材CD "
    xSql = xSql & "       , [S_仕入伝票MF].仕入数量  "
    xSql = xSql & "    FROM [S_仕入伝票HF] WITH (NOLOCK, INDEX (IDX_S_仕入伝票HF8)) "
    xSql = xSql & " LEFT JOIN [S_仕入伝票MF] WITH(NOLOCK)"
    xSql = xSql & " ON  [S_仕入伝票MF].[企業CD] = [S_仕入伝票HF].[企業CD]"
    xSql = xSql & " AND [S_仕入伝票MF].[企業伝票番号] = [S_仕入伝票HF].[企業伝票番号]"
    xSql = xSql & " WHERE [S_仕入伝票HF].企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [S_仕入伝票HF].店舗CD = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [S_仕入伝票HF].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [S_仕入伝票HF].[精算仕入日] >= ?"
    xSql = xSql & " AND [S_仕入伝票HF].[伝票区分] <> 2" '0:仕入または1:返品
    Call xParameterList.AddVarchar(DateAdd("d", 1, apstrShimeEndDate), 10)     '精算仕入日:Varchar(10)
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        '経費科目を在庫計上しない場合、「[M_科目].[経費区分] <> 1」とする。
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " WHERE [M_科目].[企業CD] = [S_仕入伝票HF].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = [S_仕入伝票HF].[科目CD]"
        xSql = xSql & " AND [M_科目].[経費区分] <> 1"
        xSql = xSql & ")"
    End If
    xSql = xSql & ") tmp"
    xSql = xSql & ";"    
    
    'SQL文（仕入入庫数の登録）
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [仕入入庫数] = TMP.仕入入庫数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",SUM([S_仕入伝票].[仕入数量] * (CASE [S_仕入伝票].[伝票区分] WHEN 1 THEN -1 ELSE 1 END)) AS 仕入入庫数"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN " & xTempTableName & " AS [S_仕入伝票] WITH(NOLOCK)"
    xSql = xSql & " ON [S_仕入伝票].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [S_仕入伝票].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [S_仕入伝票].[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND [S_仕入伝票].[精算仕入日] > [WG_棚卸入力2015].[直近棚卸日]"
    xSql = xSql & " AND [S_仕入伝票].[精算仕入日] <= [WG_棚卸入力2015].[年月日]"
    xSql = xSql & " AND [S_仕入伝票].[伝票区分] <> 2" '0:仕入または1:返品
    xSql = xSql & " AND [S_仕入伝票].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    If apobjZaikoCtl.intKeihiKamokuZaikoKeijouKubun = P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE Then
        '経費科目を在庫計上しない場合、「[M_科目].[経費区分] <> 1」とする。
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_科目] WITH(NOLOCK, INDEX(IDX_M_科目1))"
        xSql = xSql & " WHERE [M_科目].[企業CD] = [S_仕入伝票].[企業CD]"
        xSql = xSql & " AND [M_科目].[科目CD] = [S_仕入伝票].[科目CD]"
        xSql = xSql & " AND [M_科目].[経費区分] <> 1"
        xSql = xSql & ")"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND TMP.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateShiireAmount_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateShiireAmount_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateShiireAmount_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
        apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afInsertWork_UpdateShiireAmount_MeisaiSearch = True
    
End Function

Function afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch
'*  機能概要    : ワークテーブルの理論在庫数の導出項目UPDATE（廃棄出庫数）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [G_食材廃棄F]から廃棄数量を取得
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    Dim xTempTableName

    afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch = False
    
    xTempTableName = "#temp_tgf200_Haiki"

    Set xParameterList = New ParameterList
    'SQL文（一時テーブルに食材廃棄のデータを登録）
    xSql = ""
    xSql = xSql & "SELECT tmp.* INTO " & xTempTableName
    xSql = xSql & " FROM ("
    xSql = xSql & "     SELECT "
    xSql = xSql & "         [G_食材廃棄F].企業CD "
    xSql = xSql & "       , [G_食材廃棄F].店舗CD "
    xSql = xSql & "       , [G_食材廃棄F].部門CD "
    xSql = xSql & "       , [G_食材廃棄F].廃棄日 "
    xSql = xSql & "       , [G_食材廃棄F].企業食材CD "
    xSql = xSql & "       , [G_食材廃棄F].廃棄数量  "
    xSql = xSql & " FROM [G_食材廃棄F] WITH (NOLOCK) "
    xSql = xSql & " WHERE [G_食材廃棄F].企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)            '企業CD:Numeric(8, 0)
    xSql = xSql & " AND [G_食材廃棄F].店舗CD = ?"
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)          '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_食材廃棄F].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " AND [G_食材廃棄F].[廃棄日] >= ?"
    Call xParameterList.AddVarchar(DateAdd("d", 1, apstrShimeEndDate), 10)     '精算仕入日:Varchar(10)
    xSql = xSql & ") tmp"
    xSql = xSql & ";"

    'SQL文（廃棄出庫数の登録）
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [廃棄出庫数] = TMP.廃棄出庫数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",SUM([G_食材廃棄F].[廃棄数量]) AS 廃棄出庫数"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN " & xTempTableName & " AS [G_食材廃棄F] WITH(NOLOCK)"
    xSql = xSql & " ON [G_食材廃棄F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_食材廃棄F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [G_食材廃棄F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_食材廃棄F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND [G_食材廃棄F].[廃棄日] > [WG_棚卸入力2015].[直近棚卸日]"
    xSql = xSql & " AND [G_食材廃棄F].[廃棄日] <= [WG_棚卸入力2015].[年月日]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND TMP.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWork_UpdateHaikiShukkoAmount_MeisaiSearch = True
    
End Function

Function afInsertWork_UpdateShukkoAmount_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateShukkoAmount_MeisaiSearch
'*  機能概要    : ワークテーブルの理論在庫数の導出項目UPDATE（出庫数）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [G_出庫F]から出庫数量を取得
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でインデックス指定、WITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    
    afInsertWork_UpdateShukkoAmount_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [出庫数] = TMP.出庫数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",SUM([G_出庫F].[出庫数量]) AS 出庫数"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [G_出庫F] WITH(NOLOCK, INDEX(IDX_G_出庫F3))"
    xSql = xSql & " ON [G_出庫F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_出庫F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_出庫F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND [G_出庫F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [G_出庫F].[出庫日] > [WG_棚卸入力2015].[直近棚卸日]"
    xSql = xSql & " AND [G_出庫F].[出庫日] <= [WG_棚卸入力2015].[年月日]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & " AND TMP.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateShukkoAmount_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateShukkoAmount_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateShukkoAmount_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afInsertWork_UpdateShukkoAmount_MeisaiSearch = True
    
End Function

Function afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch
'*  機能概要    : ワークテーブルの理論在庫数の導出項目UPDATE（生産入庫数）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [G_生産入庫F]から入庫数量を取得
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xArray
    Dim xIdx
    
    afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [生産入庫数] = TMP.生産入庫数"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",SUM([G_生産入庫F].[入庫数量]) AS 生産入庫数"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [G_生産入庫F] WITH(NOLOCK)"
    xSql = xSql & " ON [G_生産入庫F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_生産入庫F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [G_生産入庫F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [G_生産入庫F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
    End If
    xSql = xSql & " AND [G_生産入庫F].[生産日] > [WG_棚卸入力2015].[直近棚卸日]"
    xSql = xSql & " AND [G_生産入庫F].[生産日] <= [WG_棚卸入力2015].[年月日]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    If apblnBumonIsSelected Then
        xSql = xSql & " AND [WG_棚卸入力2015].[部門CD] = ?"
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWork_UpdateSeisanNyukoAmount_MeisaiSearch = True
    
End Function


Function afInsertWGChukanTanaoroshi_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWGChukanTanaoroshi_MeisaiSearch
'*  機能概要    : 中間ワークテーブル（単位別レコード）を作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 対象食材の単価単位・その他使用単位を登録
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    
    afInsertWGChukanTanaoroshi_MeisaiSearch = False
    
    'ワーク登録分のINSERT
    If Not afInsertWGChukanTanaoroshiByWork_MeisaiSearch() Then
        Exit Function
    End If
    
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI Then
        '実績データ分のINSERT（※マスタデータにかかわらず出力するため）
        If Not afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch() Then
            Exit Function
        End If
    End If
    
    '食材別行番号のUPDATE
    If Not afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch() Then
        Exit Function
    End If
    
    afInsertWGChukanTanaoroshi_MeisaiSearch = True
    
End Function

Function afInsertWGChukanTanaoroshiByWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWGChukanTanaoroshiByWork_MeisaiSearch
'*  機能概要    : 中間ワークテーブル（単位別レコード）を作成（ワーク登録分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xObjArgument
    Dim xRcdCount
    Dim xblnRequireUnion
    
    afInsertWGChukanTanaoroshiByWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WG_中間棚卸2015] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[変換倍率]"
    xSql = xSql & ",[単位CD]"
    xSql = xSql & ",[単位名称]"
    xSql = xSql & ",[棚卸単価]"
    xSql = xSql & ",[棚卸数]"
    xSql = xSql & ",[検索時棚卸単価]"
    xSql = xSql & ",[検索時棚卸数]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[賞味期限]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",変換単位データ.[変換倍率]"
    xSql = xSql & ",変換単位データ.[単位CD]"
    xSql = xSql & ",[M_単位].[単位名称]"
    xSql = xSql & ",変換単位データ.[棚卸単価]"
    Select Case apobjZaikoCtl.intBunruiBetsuTanaKubun
    Case P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI
        xSql = xSql & ",CASE WHEN ([WG_棚卸入力2015].在庫取扱終了日 < [WG_棚卸入力2015].[年月日] And [G_中間棚卸F].[棚卸数] IS NULL) THEN 0 ELSE [G_中間棚卸F].[棚卸数] END AS 棚卸数"
        xSql = xSql & ",[G_中間棚卸F].[棚卸単価] AS 検索時棚卸単価"
        xSql = xSql & ",[G_中間棚卸F].[棚卸数] AS 検索時棚卸数"
    Case P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI
        xSql = xSql & ",CASE WHEN ([WG_棚卸入力2015].在庫取扱終了日 < [WG_棚卸入力2015].[年月日] And [G_中間分類棚卸F].[棚卸数] IS NULL) THEN 0 ELSE [G_中間分類棚卸F].[棚卸数] END AS 棚卸数"
        xSql = xSql & ",[G_中間分類棚卸F].[棚卸単価] AS 検索時棚卸単価"
        xSql = xSql & ",[G_中間分類棚卸F].[棚卸数] AS 検索時棚卸数"
    Case P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION
        'TODO: 次フェーズで対応
        xSql = xSql & ",[WG_棚卸入力2015].[棚卸数]"
        xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価] AS 検索時棚卸単価"
        xSql = xSql & ",[WG_棚卸入力2015].[棚卸数] AS 検索時棚卸数"
    End Select
    xSql = xSql & ",[G_棚卸備考F].[納品日]"
    xSql = xSql & ",[G_棚卸備考F].[賞味期限]"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    '変換単位データ
    xSql = xSql & " INNER JOIN ("
    xblnRequireUnion = False
    If apobjZaikoCtl.blnUseTankaTani Then
        '単価単位
        xSql = xSql & "SELECT"
        xSql = xSql & " [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価] AS 棚卸単価"
        xSql = xSql & ",CONVERT(DECIMAL(23,15), 1) AS 変換倍率"
        xSql = xSql & ",[WG_棚卸入力2015].[単位CD] AS 単位CD"
        xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        xblnRequireUnion = True
    End If
    If apobjZaikoCtl.blnUseTanaoroshiTani Or apobjZaikoCtl.intTankaTaniUseKubun = P_CON_TANKA_TANI_USE_KUBUN_TANA_PRIORITY Then
        If xblnRequireUnion Then
            xSql = xSql & " UNION "
        End If
        '棚卸単位
        xSql = xSql & "SELECT"
        xSql = xSql & " [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ",ISNULL([WG_棚卸入力2015].[棚卸単価] / NULLIF([M_棚卸単位変換].[変換倍率], 0), [WG_棚卸入力2015].[棚卸単価]) AS 棚卸単価"
        xSql = xSql & ",CONVERT(DECIMAL(23,15), ISNULL([M_棚卸単位変換].[変換倍率], 1)) AS 変換倍率"
        xSql = xSql & ",ISNULL([M_棚卸単位変換].[変換後単価単位], [WG_棚卸入力2015].[単位CD]) AS 単位CD"
        xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN [M_棚卸単位変換] WITH(NOLOCK)"
        xSql = xSql & " ON [M_棚卸単位変換].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[仕入先CD] = [WG_棚卸入力2015].[仕入先CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[配送部門CD] = [WG_棚卸入力2015].[配送部門CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[業者食材CD] = [WG_棚卸入力2015].[業者食材CD]"
        xSql = xSql & " AND [M_棚卸単位変換].[単価単位] = [WG_棚卸入力2015].[単位CD]"
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        xblnRequireUnion = True
    End If
    If apobjZaikoCtl.blnUseHacchuTani Then
        If xblnRequireUnion Then
            xSql = xSql & " UNION "
        End If
        Set xObjArgument = New Argument_TenpoShiyoShokuzai 
        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
        '発注単位
        xSql = xSql & "SELECT"
        xSql = xSql & " [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[棚卸単価] *"
        xSql = xSql & " CASE WHEN 店舗使用食材.[半製品区分] = 1 OR 店舗使用食材.[配送部門CD] <> 0"
        xSql = xSql & " THEN 店舗使用食材.[本部入数]"
        xSql = xSql & " ELSE 店舗使用食材.[発注入数]"
        xSql = xSql & " END AS 棚卸単価"
        xSql = xSql & ",ISNULL(CASE WHEN 店舗使用食材.[半製品区分] = 1 OR 店舗使用食材.[配送部門CD] <> 0"
        xSql = xSql & " THEN 1 / NULLIF(CONVERT(DECIMAL(23,15), 店舗使用食材.[本部入数]), 0)"
        xSql = xSql & " ELSE 1 / NULLIF(CONVERT(DECIMAL(23,15), 店舗使用食材.[発注入数]), 0)"
        xSql = xSql & " END, 1) AS 変換倍率"
        xSql = xSql & ",CASE WHEN 店舗使用食材.[半製品区分] = 1 OR 店舗使用食材.[配送部門CD] <> 0"
        xSql = xSql & " THEN 店舗使用食材.[本部発注単位]"
        xSql = xSql & " ELSE 店舗使用食材.[発注単位]"
        xSql = xSql & " END AS 単位CD"
        xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
        xSql = xSql & " ON 店舗使用食材.[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND 店舗使用食材.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND 店舗使用食材.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " AND 店舗使用食材.[開始日] <= [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " AND 店舗使用食材.[終了日] > [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        xSql = xSql & " AND ISNULL(店舗使用食材.[発注入数], '') <> ''"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        Set xObjArgument = Nothing
        xblnRequireUnion = True
    End If
    If apobjZaikoCtl.blnUseChoriTani Then
        If xblnRequireUnion Then
            xSql = xSql & " UNION "
        End If
        Set xObjArgument = New Argument_TenpoShiyoShokuzai
        xObjArgument.Select_KigyoItem = True
        '調理単位
        xSql = xSql & "SELECT"
        xSql = xSql & " [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & ",ISNULL([WG_棚卸入力2015].[棚卸単価] / NULLIF(店舗使用食材.[調理倍率],0), 0) AS 棚卸単価"
        xSql = xSql & ",CONVERT(DECIMAL(23,15), 店舗使用食材.[調理倍率]) AS 変換倍率"
        xSql = xSql & ",店舗使用食材.[調理単位CD] AS 単位CD"
        xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
        xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
        xSql = xSql & " ON 店舗使用食材.[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND 店舗使用食材.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND 店舗使用食材.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
        xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
        Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
        Set xObjArgument = Nothing
    End If
    xSql = xSql & ") AS 変換単位データ"
    xSql = xSql & " ON 変換単位データ.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI Then
        xSql = xSql & " LEFT JOIN [G_中間棚卸F] WITH(NOLOCK)"
        xSql = xSql & " ON [G_中間棚卸F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [G_中間棚卸F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [G_中間棚卸F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
        xSql = xSql & " AND [G_中間棚卸F].[年月日] = [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " AND [G_中間棚卸F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " AND [G_中間棚卸F].[変換倍率] = CONVERT(DECIMAL(23,15), 変換単位データ.[変換倍率])"
        xSql = xSql & " AND [G_中間棚卸F].[単位CD] = 変換単位データ.[単位CD]"
    End If
    If apobjZaikoCtl.intBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI Then
        xSql = xSql & " LEFT JOIN [G_中間分類棚卸F] WITH(NOLOCK)"
        xSql = xSql & " ON [G_中間分類棚卸F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[年月日] = [WG_棚卸入力2015].[年月日]"
        xSql = xSql & " AND [G_中間分類棚卸F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[変換倍率] = CONVERT(DECIMAL(23,15), 変換単位データ.[変換倍率])"
        xSql = xSql & " AND [G_中間分類棚卸F].[単位CD] = 変換単位データ.[単位CD]"
        xSql = xSql & " AND [G_中間分類棚卸F].[発注分類CD] = ?"
        xSql = xSql & " AND [G_中間分類棚卸F].[登録区分] = ?"
        If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 10000 Then
            '店舗発注分類
            Call xParameterList.AddNumeric(aplngHacchuBunrui, 4, 0)         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        ElseIf aplngHacchuBunrui > 10000 And aplngHacchuBunrui < 20000 Then
            '業態発注分類
            Call xParameterList.AddNumeric(aplngHacchuBunrui - 10000, 4, 0) '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(1)                               '登録区分:Integer
        ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED Then
            '888888888:"いずれの発注分類にも含まれない食材"
            Call xParameterList.AddNumeric(0, 4, 0)                         '発注分類CD:Numeric(4, 0)
            Call xParameterList.AddInteger(0)                               '登録区分:Integer
        Else
            '発注分類単位の場合・未選択はＮＧ
            Call csOutputLogTxt(0, "afInsertWGChukanTanaoroshiByWork_MeisaiSearch(kensakuLoad_meisai.asp):発注分類未選択", "Error", apstrLogName)
            apintResultCode = G_CON_RESULT_CODE_NG
            Set xParameterList = Nothing
            Exit Function
        End If
    End If
    xSql = xSql & " LEFT JOIN [G_棚卸備考F] WITH(NOLOCK)"
    xSql = xSql & " ON [G_棚卸備考F].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [G_棚卸備考F].[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & " AND [G_棚卸備考F].[部門CD] = [WG_棚卸入力2015].[部門CD]"
    xSql = xSql & " AND [G_棚卸備考F].[年月日] = [WG_棚卸入力2015].[年月日]"
    xSql = xSql & " AND [G_棚卸備考F].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [G_棚卸備考F].[変換倍率] = CONVERT(DECIMAL(23,15), 変換単位データ.[変換倍率])"
    xSql = xSql & " AND [G_棚卸備考F].[単位CD] = 変換単位データ.[単位CD]"
    xSql = xSql & " LEFT JOIN [M_単位] WITH(NOLOCK)"
    xSql = xSql & " ON [M_単位].[単位CD] = 変換単位データ.[単位CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[店舗CD] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWGChukanTanaoroshiByWork_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWGChukanTanaoroshiByWork_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWGChukanTanaoroshiByWork_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWGChukanTanaoroshiByWork_MeisaiSearch = True
    
End Function

Function afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch
'*  機能概要    : 中間ワークテーブル（単位別レコード）を作成（実績データ分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch = False
    
    If apobjZaikoCtl.intBunruiBetsuTanaKubun <> P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI Then
        Exit Function
    End If
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WG_中間棚卸2015] "
    xSql = xSql & "([作成日時]"
    xSql = xSql & ",[AspitID]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[企業食材CD]"
    xSql = xSql & ",[変換倍率]"
    xSql = xSql & ",[単位CD]"
    xSql = xSql & ",[単位名称]"
    xSql = xSql & ",[棚卸単価]"
    xSql = xSql & ",[棚卸数]"
    xSql = xSql & ",[検索時棚卸単価]"
    xSql = xSql & ",[検索時棚卸数]"
    xSql = xSql & ",[納品日]"
    xSql = xSql & ",[賞味期限]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [作成日時]"
    xSql = xSql & ",? AS [AspitID]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & ",[G_中間棚卸F].[企業CD]"
    xSql = xSql & ",[G_中間棚卸F].[企業食材CD]"
    xSql = xSql & ",[G_中間棚卸F].[変換倍率]"
    xSql = xSql & ",[G_中間棚卸F].[単位CD]"
    xSql = xSql & ",[M_単位].[単位名称]"
    xSql = xSql & ",[G_中間棚卸F].[棚卸単価]"
    xSql = xSql & ",[G_中間棚卸F].[棚卸数]"
    xSql = xSql & ",[G_中間棚卸F].[棚卸単価] AS 検索時棚卸単価"
    xSql = xSql & ",[G_中間棚卸F].[棚卸数] AS 検索時棚卸数"
    xSql = xSql & ",[G_棚卸備考F].[納品日]"
    xSql = xSql & ",[G_棚卸備考F].[賞味期限]"
    xSql = xSql & " FROM [G_中間棚卸F] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_単位] WITH(NOLOCK)"
    xSql = xSql & " ON [M_単位].[単位CD] = [G_中間棚卸F].[単位CD]"
    xSql = xSql & " LEFT JOIN [G_棚卸備考F] WITH(NOLOCK)"
    xSql = xSql & " ON [G_棚卸備考F].[企業CD] = [G_中間棚卸F].[企業CD]"
    xSql = xSql & " AND [G_棚卸備考F].[店舗CD] = [G_中間棚卸F].[店舗CD]"
    xSql = xSql & " AND [G_棚卸備考F].[部門CD] = [G_中間棚卸F].[部門CD]"
    xSql = xSql & " AND [G_棚卸備考F].[年月日] = [G_中間棚卸F].[年月日]"
    xSql = xSql & " AND [G_棚卸備考F].[企業食材CD] = [G_中間棚卸F].[企業食材CD]"
    xSql = xSql & " AND [G_棚卸備考F].[変換倍率] = [G_中間棚卸F].[変換倍率]"
    xSql = xSql & " AND [G_棚卸備考F].[単位CD] = [G_中間棚卸F].[単位CD]"
    xSql = xSql & " WHERE [G_中間棚卸F].[企業CD] = ?"
    xSql = xSql & " AND [G_中間棚卸F].[店舗CD] = ?"
    xSql = xSql & " AND [G_中間棚卸F].[部門CD] = ?"
    xSql = xSql & " AND [G_中間棚卸F].[年月日] = ?"
    Call xParameterList.AddNumeric(aplngKigyo, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)      '店舗CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(apintBumon, 4, 0)        '部門CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)'年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & " AND EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業CD] = [G_中間棚卸F].[企業CD]"
    xSql = xSql & " AND [WG_棚卸入力2015].[企業食材CD] = [G_中間棚卸F].[企業食材CD]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)  
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & ")"
    xSql = xSql & " AND NOT EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_中間棚卸2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WG_中間棚卸2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [G_中間棚卸F].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [G_中間棚卸F].[企業食材CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[変換倍率] = [G_中間棚卸F].[変換倍率]"
    xSql = xSql & " AND [WG_中間棚卸2015].[単位CD] = [G_中間棚卸F].[単位CD]"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & ")"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'INSERT実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afInsertWGChukanTanaoroshiByJisseki_MeisaiSearch = True
    
End Function


Function afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch
'*  機能概要    : 中間ワークテーブルの食材別行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 「食材別行番号」は画面上の同一行内の行番号。
'*              : afUpdateWork_Input_Row2の更新キーとして使用する。
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_中間棚卸2015] SET"
    xSql = xSql & " [食材別行番号] = TMP.食材別行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_中間棚卸2015].[作成日時]"
    xSql = xSql & ",[WG_中間棚卸2015].[AspitID]"
    xSql = xSql & ",[WG_中間棚卸2015].[企業CD]"
    xSql = xSql & ",[WG_中間棚卸2015].[企業食材CD]"
    xSql = xSql & ",[WG_中間棚卸2015].[変換倍率]"
    xSql = xSql & ",[WG_中間棚卸2015].[単位CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(PARTITION BY"
    xSql = xSql & " [WG_中間棚卸2015].[作成日時]"
    xSql = xSql & ",[WG_中間棚卸2015].[AspitID]"
    xSql = xSql & ",[WG_中間棚卸2015].[企業CD]"
    xSql = xSql & ",[WG_中間棚卸2015].[企業食材CD]"
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WG_中間棚卸2015].[変換倍率]"
    xSql = xSql & ",[WG_中間棚卸2015].[単位CD]"
    xSql = xSql & ") AS 食材別行番号"
    xSql = xSql & " FROM [WG_中間棚卸2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WG_中間棚卸2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [WG_中間棚卸2015].[作成日時]"
    xSql = xSql & " AND TMP.[AspitID] = [WG_中間棚卸2015].[AspitID]"
    xSql = xSql & " AND TMP.[企業CD] = [WG_中間棚卸2015].[企業CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [WG_中間棚卸2015].[企業食材CD]"
    xSql = xSql & " AND TMP.[変換倍率] = [WG_中間棚卸2015].[変換倍率]"
    xSql = xSql & " AND TMP.[単位CD] = [WG_中間棚卸2015].[単位CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWGChukanTanaoroshiRowNumber2_MeisaiSearch = True
    
End Function


Function afUpdateWork_OutputPrice()
'************************************************************************
'*  関数名      : Function afUpdateWork_OutputPrice
'*  機能概要    : 中間ワークテーブルの出力用単価と金額を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） 新規作成 by 村山
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    Dim xObjArgument
    
    afUpdateWork_OutputPrice = False
    
    '----------------------------------------
    ' WG_中間棚卸2015の更新
    '----------------------------------------
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE WG_中間棚卸2015 "
    xSql = xSql & " SET [棚卸単価_出力用]       = IsNull(TMP.[棚卸単価_出力用]      , WG_中間棚卸2015.[棚卸単価]      ) "
    xSql = xSql & "   , [検索時棚卸単価_出力用] = IsNull(TMP.[検索時棚卸単価_出力用], WG_中間棚卸2015.[検索時棚卸単価]) "
    xSql = xSql & " FROM ( "
    xSql = xSql & "         SELECT "
    xSql = xSql & "             WG_中間棚卸2015.[作成日時] "
    xSql = xSql & "             , WG_中間棚卸2015.[AspitID] "
    xSql = xSql & "             , WG_中間棚卸2015.[企業CD] "
    xSql = xSql & "             , WG_中間棚卸2015.[企業食材CD] "  
    xSql = xSql & "             , WG_中間棚卸2015.[変換倍率] "
    xSql = xSql & "             , WG_中間棚卸2015.[単位CD] "
    
    xSql = xSql & "             , CASE "
    xSql = xSql & "                 WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 AND "
    xSql = xSql & "                 ( CASE WHEN ? >= 店舗使用食材.[新消費税区分開始日] "
    xSql = xSql & "                       THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
    xSql = xSql & "                       ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
    xSql = xSql & "                       END "
    xSql = xSql & "                 ) = 1 "
    xSql = xSql & "                 THEN CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
    xSql = xSql & "                      THEN dbo.fn_金額計算_小数端数処理( ( WG_中間棚卸2015.[棚卸単価] * 100 ) / "
    xSql = xSql & "                          ( 100 + ( CASE WHEN ? >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "                      ELSE dbo.fn_金額計算_小数端数処理( ( WG_中間棚卸2015.[棚卸単価] * 100 ) / "
    xSql = xSql & "                          ( 100 + ( CASE WHEN ? >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "                      END "
    xSql = xSql & "                 ELSE WG_中間棚卸2015.[棚卸単価] "
    xSql = xSql & "                 END AS 棚卸単価_出力用 "
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    
    xSql = xSql & "             , CASE "
    xSql = xSql & "                 WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 AND "
    xSql = xSql & "                 ( CASE WHEN ? >= 店舗使用食材.[新消費税区分開始日] "
    xSql = xSql & "                       THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
    xSql = xSql & "                       ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
    xSql = xSql & "                       END "
    xSql = xSql & "                 ) = 1 "
    xSql = xSql & "                 THEN CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
    xSql = xSql & "                      THEN dbo.fn_金額計算_小数端数処理( ( WG_中間棚卸2015.[検索時棚卸単価] * 100 ) / "
    xSql = xSql & "                          ( 100 + ( CASE WHEN ? >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "                      ELSE dbo.fn_金額計算_小数端数処理( ( WG_中間棚卸2015.[検索時棚卸単価] * 100 ) / "
    xSql = xSql & "                          ( 100 + ( CASE WHEN ? >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "                      END "
    xSql = xSql & "                 ELSE WG_中間棚卸2015.[検索時棚卸単価] "
    xSql = xSql & "                 END AS 検索時棚卸単価_出力用 "
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    
    xSql = xSql & "         FROM "
    xSql = xSql & "             WG_中間棚卸2015 WITH (NOLOCK)"
    
    xSql = xSql & "             LEFT JOIN WG_棚卸入力2015 WITH (NOLOCK)"
    xSql = xSql & "             ON WG_棚卸入力2015.[作成日時] = WG_中間棚卸2015.[作成日時] "
    xSql = xSql & "             AND WG_棚卸入力2015.[AspitID] = WG_中間棚卸2015.[AspitID] "
    xSql = xSql & "             AND WG_棚卸入力2015.[企業CD] = WG_中間棚卸2015.[企業CD] "
    xSql = xSql & "             AND WG_棚卸入力2015.[企業食材CD] = WG_中間棚卸2015.[企業食材CD] "
    Set xObjArgument = New Argument_TenpoShiyoShokuzai 
    xObjArgument.Select_ShiiresakiItem = True
    xSql = xSql & "             LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & "                 ON 店舗使用食材.[企業CD] = [WG_中間棚卸2015].[企業CD]"
    xSql = xSql & "                 AND 店舗使用食材.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & "                 AND 店舗使用食材.[企業食材CD] = [WG_中間棚卸2015].[企業食材CD]"
    xSql = xSql & "                 AND 店舗使用食材.[開始日] <= ? "
    xSql = xSql & "                 AND 店舗使用食材.[終了日] > ? "
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & "             LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "                 ON WG_中間棚卸2015.[企業CD] = M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] "
    xSql = xSql & "             LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
    xSql = xSql & "                 ON WG_中間棚卸2015.[企業CD] = M_企業仕入先.[企業CD] "
    xSql = xSql & "                 AND 店舗使用食材.[仕入先CD] = M_企業仕入先.[仕入先CD] "
    xSql = xSql & "             LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "                 ON M_ｺﾝﾄﾛｰﾙ.[ID] = 1 "
    xSql = xSql & "         WHERE "
    xSql = xSql & "             WG_中間棚卸2015.[作成日時] = ? "
    xSql = xSql & "             AND WG_中間棚卸2015.[AspitID] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & "     ) AS TMP "
    xSql = xSql & " WHERE "
    xSql = xSql & "     WG_中間棚卸2015.[作成日時] = TMP.[作成日時] "
    xSql = xSql & "     AND WG_中間棚卸2015.[AspitID] = TMP.[AspitID] "
    xSql = xSql & "     AND WG_中間棚卸2015.[企業CD] = TMP.[企業CD] "
    xSql = xSql & "     AND WG_中間棚卸2015.[企業食材CD] = TMP.[企業食材CD] "
    xSql = xSql & "     AND WG_中間棚卸2015.[変換倍率] = TMP.[変換倍率] "
    xSql = xSql & "     AND WG_中間棚卸2015.[単位CD] = TMP.[単位CD] "
    
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_OutputPrice(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    
    '----------------------------------------
    ' WG_棚卸入力2015の更新
    '----------------------------------------
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WG_棚卸入力2015 "
    xSql = xSql & "   SET [棚卸単価_計算用] = IsNull(TMP.計算用棚卸単価, WG_棚卸入力2015.[棚卸単価]) "
    xSql = xSql & "  FROM (SELECT [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & "             , [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & "             , [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & "             , [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & "             , [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & "             , [WG_棚卸入力2015].[部門CD]"
    xSql = xSql & "             , [WG_棚卸入力2015].[年月日]"
    xSql = xSql & "             , CASE WHEN     M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 "
    xSql = xSql & "                         AND (CASE WHEN ? >= 店舗使用食材.[新消費税区分開始日] "
    xSql = xSql & "                                   THEN ISNULL(店舗使用食材.[新消費税区分], 0) "
    xSql = xSql & "                                   ELSE ISNULL(店舗使用食材.[消費税区分], 0) "
    xSql = xSql & "                               END ) = 1 "
    xSql = xSql & "                    THEN CASE WHEN 店舗使用食材.[消費税率区分] = 1 "
    xSql = xSql & "                              THEN dbo.fn_金額計算_小数端数処理( ( WG_棚卸入力2015.[棚卸単価] * 100 ) / ( 100 + ( CASE WHEN ? >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新消費税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧消費税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "                              ELSE dbo.fn_金額計算_小数端数処理( ( WG_棚卸入力2015.[棚卸単価] * 100 ) / ( 100 + ( CASE WHEN ? >= M_ｺﾝﾄﾛｰﾙ.[新消費税開始日] THEN M_ｺﾝﾄﾛｰﾙ.[新軽減税率] ELSE M_ｺﾝﾄﾛｰﾙ.[旧軽減税率] END ) ), 3, M_企業仕入先.[消費税端数処理区分] ) "
    xSql = xSql & "                          END "
    xSql = xSql & "                    ELSE WG_棚卸入力2015.[棚卸単価] "
    xSql = xSql & "                END AS 計算用棚卸単価 "
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & "          FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    Set xObjArgument = New Argument_TenpoShiyoShokuzai 
    xObjArgument.Select_ShiiresakiItem = True
    xSql = xSql & "          LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(aplngKigyo,apintTenpoCd,xObjArgument) & ") AS 店舗使用食材"
    Set xObjArgument = Nothing
    xSql = xSql & "            ON 店舗使用食材.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & "           AND 店舗使用食材.[店舗CD] = [WG_棚卸入力2015].[店舗CD]"
    xSql = xSql & "           AND 店舗使用食材.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & "           AND 店舗使用食材.[開始日] <= ? "
    xSql = xSql & "           AND 店舗使用食材.[終了日] > ? "
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    Call xParameterList.AddVarchar(apdateTanaoroshiDate, 10)    '年月日:Varchar(10) ※棚卸実施日
    xSql = xSql & "          LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "            ON WG_棚卸入力2015.[企業CD] = M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] "
    xSql = xSql & "          LEFT JOIN M_企業仕入先 WITH (NOLOCK) "
    xSql = xSql & "            ON WG_棚卸入力2015.[企業CD] = M_企業仕入先.[企業CD] "
    xSql = xSql & "           AND 店舗使用食材.[仕入先CD] = M_企業仕入先.[仕入先CD] "
    xSql = xSql & "          LEFT JOIN M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "            ON M_ｺﾝﾄﾛｰﾙ.[ID] = 1 "
    xSql = xSql & "         WHERE WG_棚卸入力2015.[作成日時] = ? "
    xSql = xSql & "           AND WG_棚卸入力2015.[AspitID] = ? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & "     ) AS TMP "
    xSql = xSql & " WHERE WG_棚卸入力2015.[作成日時] = TMP.[作成日時] "
    xSql = xSql & "   AND WG_棚卸入力2015.[AspitID] = TMP.[AspitID] "
    xSql = xSql & "   AND WG_棚卸入力2015.[企業CD] = TMP.[企業CD] "
    xSql = xSql & "   AND WG_棚卸入力2015.[企業食材CD] = TMP.[企業食材CD] "
    xSql = xSql & "   AND WG_棚卸入力2015.[店舗CD] = TMP.[店舗CD] "
    xSql = xSql & "   AND WG_棚卸入力2015.[部門CD] = TMP.[部門CD] "
    xSql = xSql & "   AND WG_棚卸入力2015.[年月日] = TMP.[年月日] "
    
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_OutputPrice(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    
    afUpdateWork_OutputPrice = True
    
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.8.11  発注分類登録がない食材で棚卸実施日に実棚があるのみの場合に画面に表示されないバグを修正 by 高木
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応・取扱終了分表示対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              :              大分類/中分類順指定時の表示順修正 by 土井
'*              : Rev 16.3.9   在庫取扱中かどうかの判断の不具合修正（取扱終了日は取扱中に含む） by 森川
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xRcdCount
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [行番号] = 0"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_RowNumber:1")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_RowNumber:1", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WG_棚卸入力2015] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & ",[WG_棚卸入力2015].[AspitID]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    Select Case apintSortOrder
    Case P_CON_SORT_ORDER_HACCHU_BUNRUI
        If aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000 Then
            '発注分類指定時（発注分類1つ固定）
            xSql = xSql & " CASE WHEN [WG_棚卸入力2015].[発注分類CD] IS NULL THEN 1 ELSE 0 END"
            xSql = xSql & ",[WG_棚卸入力2015].[優先順位]"
            xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
        ElseIf aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY Then
            '999999999:"いずれかの発注分類に含まれる食材"（発注分類が複数まぜこぜ）
            xSql = xSql & " CASE WHEN [WG_棚卸入力2015].[発注分類CD] IS NULL THEN 1 ELSE 0 END"
            xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
        Else
            'その他
            xSql = xSql & " [WG_棚卸入力2015].[企業食材CD]"
        End If
    Case P_CON_SORT_ORDER_SHOKUZAI_CODE
        If (aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000) Or aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY Then
            xSql = xSql & " CASE WHEN [WG_棚卸入力2015].[発注分類CD] IS NULL THEN 1 ELSE 0 END"
            xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
        Else
            xSql = xSql & " [WG_棚卸入力2015].[企業食材CD]"
        End If
    Case P_CON_SORT_ORDER_DAI_CHU_BUNRUI
        If (aplngHacchuBunrui > 0 And aplngHacchuBunrui < 20000) Or aplngHacchuBunrui = G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY Then
            xSql = xSql & " CASE WHEN [WG_棚卸入力2015].[発注分類CD] IS NULL THEN 1 ELSE 0 END"
            xSql = xSql & ",[WG_棚卸入力2015].[大分類CD]"
        Else
            xSql = xSql & " [WG_棚卸入力2015].[大分類CD]"
        End If
        xSql = xSql & ",[WG_棚卸入力2015].[中分類CD]"
        xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"
    End Select
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    If apobjZaikoCtl.intTanaRironUseKubun = P_CON_TANA_RIRON_USE_KUBUN_RIRON Then
        '取扱中であるか、理論在庫数＞０である物だけを表示対象
        xSql = xSql & " AND ([WG_棚卸入力2015].[在庫取扱終了日] >= [WG_棚卸入力2015].[年月日] OR [WG_棚卸入力2015].[計算列_理論在庫数] > 0 OR [WG_棚卸入力2015].[棚卸数] > 0)"
    End If
    If apblnShowOnlyZaikoPositive Then
        xSql = xSql & " AND ([WG_棚卸入力2015].[発注分類CD] IS NOT NULL OR ([WG_棚卸入力2015].[発注分類CD] IS NULL AND ([WG_棚卸入力2015].[計算列_理論在庫数] > 0 OR [WG_棚卸入力2015].[棚卸数] > 0)))"
    End If
    If apstrSourceId = "imgFilterByWarning_MeisaiSearch" Then
        xSql = xSql & " AND [WG_棚卸入力2015].[W条件ﾌﾗｸﾞ] = 1"
    End If
    If apstrSourceId = "imgFilterByError_MeisaiSearch" Then
        xSql = xSql & " AND [WG_棚卸入力2015].[E条件ﾌﾗｸﾞ] = 1"
    End If
    If apstrSourceId = "imgFilterByDiscon_MeisaiSearch" Then
        xSql = xSql & " AND [WG_棚卸入力2015].[在庫取扱終了日] < [WG_棚卸入力2015].[年月日]"
    End If
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND TMP.[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND TMP.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND TMP.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    'UPDATE実行
    Call csMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_RowNumber:2")
    Call csSQLMonitorLog("kensakuLoad_meisai.asp", "afUpdateWork_RowNumber:2", xSql, xParameterList)
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afUpdateWork_RowNumber = True
    
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.2.8   タイムアウトエラー対応でWITH(NOLOCK)追加対応 by tamura
'*              : Rev 16.3.9   在庫取扱中かどうかの判断の不具合修正（取扱終了日は取扱中に含む） by 森川
'*              : Rev 16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 16.10.3  DBタイムアウト対応 by 末永
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.8.5   検索実行時の件数取得不具合修正(help-4016) by 末永
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 21.10.22 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号終了
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGetWorkDataList = False
    
    xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
    xlngRecordTo   = apintDisplayCount * apintCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngDataCount = CLng(xTemp)
        '抽出上限オーバー
        If aplngDataCount > P_CON_MAX_COUNT_OVER Then
            apintResultCode = P_CON_RESULT_CODE_COUNT_OVER
            Set xParameterList = Nothing
            Exit Function
        End If
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    If aplngDataCount = 0 Then
        Erase aparrRecordTbl
        Set xParameterList = Nothing
        afGetWorkDataList = True
        Exit Function
    End If
    xParameterList.Clear()
    
    If apstrSourceId = "" Then
        '検索ボタン押下時
        
        'SQL文(検索条件店舗名テキスト取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " CONVERT(VARCHAR, [店舗CD]) + ' ' + [店舗名称]"
        xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
        xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
        xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apstrTenpoNameText, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            apstrTenpoNameText = ""
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        
        'SQL文(検索条件部門名テキスト取得)
        xSql = ""
        xSql = xSql & "SELECT"
        xSql = xSql & " CONVERT(VARCHAR, [部門CD]) + ' ' + [部門名称]"
        xSql = xSql & " FROM [M_部門] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [部門CD] = ?"
        Call xParameterList.AddNumeric(aplngKigyo, 8, 0)    '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(apintBumon, 4, 0)    '部門CD:Numeric(4, 0)
        xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
        xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apstrBumonNameText, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            apstrBumonNameText = ""
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                apintResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    End If
    
    
    'SQL文(警告・エラーの件数等取得)
    xSql = ""
    xSql = xSql & "SELECT SUM([WG_棚卸入力2015].[W条件ﾌﾗｸﾞ]) AS 警告の件数"
    xSql = xSql & "     , SUM([WG_棚卸入力2015].[E条件ﾌﾗｸﾞ]) AS エラーの件数"
    xSql = xSql & "     , SUM(ROUND(ISNULL([WG_棚卸入力2015].[計算列_棚卸金額],0),0)) AS 今回棚卸金額"
    xSql = xSql & "     , SUM(ROUND(ISNULL([WG_棚卸入力2015].[前回棚卸金額],0),0)) AS 前回棚卸金額"
    xSql = xSql & "     , SUM(ROUND(ISNULL(今回表示対象.[計算列_棚卸金額],0),0)) AS 現在ページ表示金額"
    xSql = xSql & "     , SUM(CASE WHEN [WG_棚卸入力2015].[年月日] > [WG_棚卸入力2015].[在庫取扱終了日] THEN 1 ELSE 0 END) AS 取扱終了件数"
    xSql = xSql & "     , CASE WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 "
    xSql = xSql & "            THEN (SELECT SUM(ROUND(ISNULL([WG_中間棚卸2015].[計算列_棚卸金額_出力用], 0), 0))"
    xSql = xSql & "                    FROM [WG_中間棚卸2015] WITH(NOLOCK)"
    xSql = xSql & "                   WHERE [WG_中間棚卸2015].[作成日時] = ?"
    xSql = xSql & "                     AND [WG_中間棚卸2015].[AspitID] = ?"
    xSql = xSql & "                 )"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & "            ELSE SUM(ROUND(ISNULL([WG_棚卸入力2015].[計算列_棚卸金額],0),0))"
    xSql = xSql & "        END AS 今回棚卸金額_出力用 "
    xSql = xSql & "     , CASE WHEN M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] = 2 "
    xSql = xSql & "            THEN (SELECT SUM(ROUND(ISNULL([WG_棚卸入力2015].[前回棚卸金額_出力用],0),0))"
    xSql = xSql & "                    FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & "                   WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & "                     AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & "                 )"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xSql = xSql & "            ELSE SUM(ROUND(ISNULL([WG_棚卸入力2015].[前回棚卸金額],0),0))"
    xSql = xSql & "        END AS 前回棚卸金額_出力用 "
    xSql = xSql & "  FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & "  LEFT JOIN [WG_棚卸入力2015] AS 今回表示対象 WITH(NOLOCK)"
    xSql = xSql & "    ON 今回表示対象.[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & "   AND 今回表示対象.[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & "   AND 今回表示対象.[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & "   AND 今回表示対象.[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & "   AND 今回表示対象.[行番号] BETWEEN ? AND ?"
    Call xParameterList.AddNumeric(xlngRecordFrom, 5, 0)    '行番号, numeric(5, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 5, 0)      '行番号, numeric(5, 0)
    xSql = xSql & "  LEFT JOIN M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & "    ON M_在庫ｺﾝﾄﾛｰﾙ.[企業CD] = [WG_棚卸入力2015].[企業CD] "
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & "   AND [WG_棚卸入力2015].[AspitID] = ?"
    If apobjZaikoCtl.intTanaRironUseKubun = P_CON_TANA_RIRON_USE_KUBUN_RIRON Then
        xSql = xSql & " AND ([WG_棚卸入力2015].[在庫取扱終了日] >= [WG_棚卸入力2015].[年月日] OR [WG_棚卸入力2015].[計算列_理論在庫数] > 0 OR [WG_棚卸入力2015].[棚卸数] > 0)"
    End If
    If apblnShowOnlyZaikoPositive Then
        xSql = xSql & " AND ([WG_棚卸入力2015].[発注分類CD] IS NOT NULL OR ([WG_棚卸入力2015].[発注分類CD] IS NULL AND ([WG_棚卸入力2015].[計算列_理論在庫数] > 0 OR [WG_棚卸入力2015].[棚卸数] > 0)))"
    End If
    xSql = xSql & " GROUP BY"
    xSql = xSql & "       M_在庫ｺﾝﾄﾛｰﾙ.[税込食材単価金額表示区分] "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrWarningCount       = CStr(cfIIf(apobjZaikoCtl.blnUseValidateWarning, xTempTbl(0, 0), 0))
        apstrErrorCount         = CStr(cfIIf(apobjZaikoCtl.blnUseValidateError, xTempTbl(1, 0), 0))
        apcurKonTanaKingakuText = xTempTbl(2, 0)
        apcurZenTanaKingakuText = xTempTbl(3, 0)
        apcurOutputKonTanaKingakuText = xTempTbl(6, 0)
        apcurOutputZenTanaKingakuText = xTempTbl(7, 0)
        apcurKonTanaKingakuExceptCurrent = cfTryCCur(xTempTbl(2, 0), 0) - cfTryCCur(xTempTbl(4, 0), 0)
        If apstrSourceId = "" Then
            apblnExistsDiscontinued = (CLng(xTempTbl(5, 0)) > 0)
        End If
    Case SQL_DATA_NONE
        apstrWarningCount = "0"
        apstrErrorCount = "0"
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(食材単位表示要否取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " CASE WHEN EXISTS"
    xSql = xSql & "(SELECT * FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS "
    xSql = xSql & "(SELECT * FROM [WG_中間棚卸2015] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WG_中間棚卸2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[単位名称] <> [WG_棚卸入力2015].[単位名称]"
    xSql = xSql & ")"
    xSql = xSql & " AND [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[行番号] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(xlngRecordFrom, 5, 0)    '行番号, numeric(5, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 5, 0)      '行番号, numeric(5, 0)
    xSql = xSql & ")"
    xSql = xSql & " THEN 1"
    xSql = xSql & " ELSE 0"
    xSql = xSql & " END"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnShowShokuzaiTani = (CLng(xTemp) = 1)
    Case SQL_DATA_NONE
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [WG_棚卸入力2015].[行番号]"             '0
    xSql = xSql & ",[WG_棚卸入力2015].[企業CD]"             '1
    xSql = xSql & ",[WG_棚卸入力2015].[発注分類CD]"         '2
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材CD]"         '3
    xSql = xSql & ",[WG_棚卸入力2015].[企業食材名称]"       '4
    xSql = xSql & ",[WG_棚卸入力2015].[規格]"               '5
    xSql = xSql & ",[WG_棚卸入力2015].[棚卸単位変換倍率] * [WG_棚卸入力2015].[前回棚卸数]"          '6
    xSql = xSql & ",[WG_棚卸入力2015].[棚卸単位変換倍率] * [WG_棚卸入力2015].[計算列_棚卸後入庫数]" '7
    xSql = xSql & ",[WG_棚卸入力2015].[棚卸単位変換倍率] * [WG_棚卸入力2015].[計算列_棚卸後出庫数]" '8
    xSql = xSql & ",[WG_棚卸入力2015].[棚卸単位変換倍率] * [WG_棚卸入力2015].[計算列_理論在庫数]"   '9
    xSql = xSql & ",[WG_棚卸入力2015].[単位名称]"           '10
    xSql = xSql & ",[WG_棚卸入力2015].[W条件ﾌﾗｸﾞ]"          '11
    xSql = xSql & ",[WG_棚卸入力2015].[E条件ﾌﾗｸﾞ]"          '12
    If apblnIsReadOnly Then
        xSql = xSql & ",ISNULL([WG_棚卸入力2015].[検索時棚卸金額],0)"   '13
    Else
        xSql = xSql & ",ISNULL([WG_棚卸入力2015].[計算列_棚卸金額_出力用],0)"  '13
    End If
    xSql = xSql & ",[WG_中間棚卸2015].[食材別行番号]"       '14
    If apblnIsReadOnly Then
        xSql = xSql & ",[WG_中間棚卸2015].[検索時棚卸単価]" '15
    Else
        xSql = xSql & ",[WG_中間棚卸2015].[棚卸単価]"       '15
    End If
    xSql = xSql & ",[WG_中間棚卸2015].[棚卸数]"             '16
    xSql = xSql & ",[WG_中間棚卸2015].[検索時棚卸数]"       '17
    xSql = xSql & ",[WG_中間棚卸2015].[計算列_棚卸金額]"    '18
    xSql = xSql & ",[WG_中間棚卸2015].[変換倍率]"           '19
    xSql = xSql & ",[WG_中間棚卸2015].[単位名称]"           '20
    xSql = xSql & ",[WG_棚卸入力2015].[年月日]"             '21
    xSql = xSql & ",[WG_棚卸入力2015].[在庫取扱終了日]"     '22
    xSql = xSql & ",[WG_棚卸入力2015].[前回棚卸数] AS 判定用前回棚卸数"         '23
    xSql = xSql & ",[WG_棚卸入力2015].[計算列_棚卸後入庫数] AS 判定用入庫数"    '24
    xSql = xSql & ",[WG_棚卸入力2015].[計算列_棚卸後出庫数] AS 判定用出庫数"    '25
    xSql = xSql & ",[WG_棚卸入力2015].[大分類CD]"           '26
    xSql = xSql & ",[M_大分類].[大分類名称]"                '27
    xSql = xSql & ",[WG_棚卸入力2015].[中分類CD]"           '28
    xSql = xSql & ",[M_中分類].[中分類名称]"                '29
    xSql = xSql & ",[WG_中間棚卸2015].[納品日]"             '30
    xSql = xSql & ",[WG_中間棚卸2015].[賞味期限]"           '31
    If apblnIsReadOnly Then
        xSql = xSql & ",[WG_中間棚卸2015].[検索時棚卸単価_出力用]" '32
    Else
        xSql = xSql & ",[WG_中間棚卸2015].[棚卸単価_出力用]"       '32
    End If
    xSql = xSql & ",ISNULL([WG_中間棚卸2015].[計算列_棚卸金額_出力用], 0) AS 棚卸金額_出力用"    '33
    xSql = xSql & " FROM [WG_棚卸入力2015] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [WG_中間棚卸2015] WITH(NOLOCK)"
    xSql = xSql & " ON [WG_中間棚卸2015].[作成日時] = [WG_棚卸入力2015].[作成日時]"
    xSql = xSql & " AND [WG_中間棚卸2015].[AspitID] = [WG_棚卸入力2015].[AspitID]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [WG_中間棚卸2015].[企業食材CD] = [WG_棚卸入力2015].[企業食材CD]"
    xSql = xSql & " LEFT JOIN [M_大分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_大分類].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [M_大分類].[大分類CD] = [WG_棚卸入力2015].[大分類CD]"
    xSql = xSql & " LEFT JOIN [M_中分類] WITH(NOLOCK)"
    xSql = xSql & " ON [M_中分類].[企業CD] = [WG_棚卸入力2015].[企業CD]"
    xSql = xSql & " AND [M_中分類].[大分類CD] = [WG_棚卸入力2015].[大分類CD]"
    xSql = xSql & " AND [M_中分類].[中分類CD] = [WG_棚卸入力2015].[中分類CD]"
    xSql = xSql & " WHERE [WG_棚卸入力2015].[作成日時] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[AspitID] = ?"
    xSql = xSql & " AND [WG_棚卸入力2015].[行番号] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時:Varchar(19)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID:Nvarchar(60)
    Call xParameterList.AddNumeric(xlngRecordFrom, 5, 0)    '行番号, numeric(5, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 5, 0)      '行番号, numeric(5, 0)
    xSql = xSql & " ORDER BY"
    xSql = xSql & " [WG_棚卸入力2015].[行番号]"
    xSql = xSql & ",[WG_中間棚卸2015].[変換倍率]"
    xSql = xSql & ",[WG_中間棚卸2015].[単位CD]"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(kensakuLoad_meisai.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        Erase aparrRecordTbl
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
    '警告とエラーの件数0は、画面上空白とする
    If apstrWarningCount = "0" Then
        apstrWarningCount = cfIIf(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "　", " ")
    End If
    If apstrErrorCount = "0" Then
        apstrErrorCount = cfIIf(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE), "　", " ")
    End If
    
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        'PCの場合
        Call asCreateHtml_MeisaiSearch_pc()
    End If
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'スマートフォンの場合
        Call asCreateHtml_MeisaiSearch_smartp()
    End If
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        'タブレットの場合
        Call asCreateHtml_MeisaiSearch_tablet()
    End If
End Sub
%>

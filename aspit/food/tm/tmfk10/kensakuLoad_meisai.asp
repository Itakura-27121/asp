<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    
    Dim apstrTenpoMulti
    Dim apstrTenpoMultiName
    Dim apstrMakerMulti
    Dim apstrMakerMultiName
    Dim apstrFormatMulti
    Dim apstrFormatMultiName
    Dim aplngYouto
    Dim aplngSearch
    Dim aplngBeforeAfter
    Dim aplngConfig
    Dim aplngConfigCheck
    Dim aplngOrder


    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngYouto                  = apRequestDataMap.GetLng("nameYouto", P_CON_YOUTO_ALL)
    aplngKigyoCd                = apRequestDataMap.GetLng("idUsableKigyo", 0)
    apstrTenpoMulti             = apRequestDataMap.GetStrNullToDefault("idUsableTenpo", "")
    aplngSearch                 = apRequestDataMap.GetLng("nameSearch", P_CON_SERCH_CONFIG)
    apstrMakerMulti             = apRequestDataMap.GetStrNullToDefault("idselMaker", "")
    apstrFormatMulti            = apRequestDataMap.GetStrNullToDefault("idselFormat", "")
    aplngKeiroCd                = apRequestDataMap.GetLng("idselKeiro", 0)
    apdateLastShushinDay        = apRequestDataMap.GetStrNullToDefault("dateLastShushinDay", "")
    aplngBeforeAfter            = apRequestDataMap.GetLng("idselBeforeAfter", 0)
    aplngConfig                 = apRequestDataMap.GetLng("nameConfig", 0)
    aplngConfigCheck            = apRequestDataMap.GetLng("idchkConfig", 0)
    aplngOrder                  = apRequestDataMap.GetLng("nameOrder", 0)
    aplngDisplayCount           = apRequestDataMap.GetInt("lngDisplayCount", P_CON_MAX_COUNT_DEFAULT)
    aplngSearchYetMode          = apRequestDataMap.GetInt("lngSearchYetMode", P_CON_SERCH_YET_MODE_OFF)
    Call csCollectOperationLog("検索画面実行")
    Call csOutputLogDebug("MAIN(kensakuLoad_meisai.asp)", "aplngConfig=" & aplngConfig, agblnDebugMode)

    apblnIsError                = apRequestDataMap.GetBool("blnIsError")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage            = apRequestDataMap.GetInt("lngCurrentPage", 1)
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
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
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If


    Set apRequestDataMap = Nothing
    
Sub asMain_MeisaiSearch()
'************************************************************************
'*  関数名      : asMain_MeisaiSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 検索結果を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
    Else
    End If
    
    '--------------------------------------------------------
    ' 画面指定に応じてワークテーブルの行番号を更新
    '--------------------------------------------------------
    If apstrSourceId = "" Then
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If
    End If
    
    '--------------------------------------------------------
    ' 明細表示用データを取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If
    If apstrSourceId = "" And aplngDataCount = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

    '--------------------------------------------------------
    ' 検索条件表示用データを取得
    '--------------------------------------------------------
    If Not afGetSearchConditions() Then
        Exit Sub
    End If
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上ﾃﾞｰﾀ取込検索] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************


    afInsertWork_MeisaiSearch = False
    
    'INSERT
    If (afInsertWorkData() = false) Then
        Exit Function
    End If
    Call csOutputLogDebug("afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)", "データ登録「INSERT-SELECT」End", agblnDebugMode)


    afInsertWork_MeisaiSearch = True
    
End Function


Function afInsertWorkData()
'************************************************************************
'*  関数名      : afInsertWorkData
'*  機能概要    : INSERT実処理（SELECT-INSERTの形）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xSqlInsert
    Dim xParameterList
    Dim xDBResult

    Dim xSqlSelect
    Dim xTableAlias
    
    afInsertWorkData = False
    xTableAlias = "TBL_UNION"
    
    Call csOutputLogDebug("afInsertWorkData(kensakuLoad_meisai.asp)", "INSERT実処理" , agblnDebugMode)

    Set xParameterList = New ParameterList
    'SQL文
    xSqlInsert = ""
    xSqlInsert = xSqlInsert & "INSERT INTO WM_売上ﾃﾞｰﾀ取込検索( "
    xSqlInsert = xSqlInsert & "    SESSIONID "
    xSqlInsert = xSqlInsert & "  , 作成日時 "
    xSqlInsert = xSqlInsert & "  , サーバー名 "
    xSqlInsert = xSqlInsert & "  , 企業CD "
    xSqlInsert = xSqlInsert & "  , 店舗CD "
    xSqlInsert = xSqlInsert & "  , 企業名称 "
    xSqlInsert = xSqlInsert & "  , 店舗名称 "
    xSqlInsert = xSqlInsert & "  , ｽﾃｰﾀｽ "
    xSqlInsert = xSqlInsert & "  , ﾒｰｶｰCD "
    xSqlInsert = xSqlInsert & "  , ﾒｰｶｰ名称 "
    xSqlInsert = xSqlInsert & "  , POS種別 "
    xSqlInsert = xSqlInsert & "  , ﾌｫｰﾏｯﾄ名称 "
    xSqlInsert = xSqlInsert & "  , POS機種名 "
    xSqlInsert = xSqlInsert & "  , 経路CD "
    xSqlInsert = xSqlInsert & "  , 経路PUTGET種類 "
    xSqlInsert = xSqlInsert & "  , 経路通信種類 "
    xSqlInsert = xSqlInsert & "  , 経路設定単位 "
    xSqlInsert = xSqlInsert & "  , 経路名称 "
    xSqlInsert = xSqlInsert & "  , 疎通要否 "
    xSqlInsert = xSqlInsert & "  , 売上実績_時間別 "
    xSqlInsert = xSqlInsert & "  , 時間別_税抜ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 時間別_単品値引ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 時間別_値引ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 時間別_席料ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 売上実績_ﾒﾆｭｰ別 "
    xSqlInsert = xSqlInsert & "  , ﾒﾆｭｰ別_税ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , ﾒﾆｭｰ別_TEC売上税抜計算 "
    xSqlInsert = xSqlInsert & "  , ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分 "
    xSqlInsert = xSqlInsert & "  , 売上実績_時間別ﾒﾆｭｰ "
    xSqlInsert = xSqlInsert & "  , 売上実績_客層別 "
    xSqlInsert = xSqlInsert & "  , 客層別_税ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 客層別_単品値引ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 客層別_値引ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 客層別_席料ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 客層別_TECﾌﾘｰ1集計区分 "
    xSqlInsert = xSqlInsert & "  , 客層別_TECﾌﾘｰ2集計区分 "
    xSqlInsert = xSqlInsert & "  , 客層別_TECﾌﾘｰ3集計区分 "
    xSqlInsert = xSqlInsert & "  , ﾒﾆｭｰ別_TECﾌﾘｰ集計区分 "
    xSqlInsert = xSqlInsert & "  , 売上実績_時間別客層 "
    xSqlInsert = xSqlInsert & "  , 売上実績_支払明細 "
    xSqlInsert = xSqlInsert & "  , 売上実績_値引明細 "
    xSqlInsert = xSqlInsert & "  , 売上実績_ﾁｹｯﾄ売上 "
    xSqlInsert = xSqlInsert & "  , ﾁｹｯﾄ_税抜ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 売上実績_ｸﾚｼﾞｯﾄ売上 "
    xSqlInsert = xSqlInsert & "  , 売上実績_ﾃｲｸｱｳﾄ売上 "
    xSqlInsert = xSqlInsert & "  , 売上実績_取消明細 "
    xSqlInsert = xSqlInsert & "  , 売上実績_売上速報 "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_店舗ﾒﾆｭｰ "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_店舗ﾒﾆｭｰ部門 "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_客層 "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_売上区分 "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_値引区分 "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社 "
    xSqlInsert = xSqlInsert & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 最終集信ﾒｰｶｰCD "
    xSqlInsert = xSqlInsert & "  , 最終集信ﾒｰｶｰ名称 "
    xSqlInsert = xSqlInsert & "  , 最終集信POS種別 "
    xSqlInsert = xSqlInsert & "  , 最終集信ﾌｫｰﾏｯﾄ名称 "
    xSqlInsert = xSqlInsert & "  , 最終集信日時 "
    xSqlInsert = xSqlInsert & "  , 集信終了日 "
    xSqlInsert = xSqlInsert & "  , 行番号 "
    xSqlInsert = xSqlInsert & "  , 集信履歴対応ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & "  , 売上日判断基準日時 "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_売上ﾁｹｯﾄ "
    xSqlInsert = xSqlInsert & "  , ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
    xSqlInsert = xSqlInsert & "  , 日報単品値割引ﾌﾗｸﾞ "
    xSqlInsert = xSqlInsert & ") "

    'INSERT-SELECTのSELECT～FROM作成
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    SESSIONID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , " & xTableAlias & ".企業CD "
    xSql = xSql & "  , " & xTableAlias & ".店舗CD "
    xSql = xSql & "  , 企業名称 "
    xSql = xSql & "  , CASE "
    xSql = xSql & "      WHEN " & xTableAlias & ".店舗名称 IS NULL AND " & xTableAlias & ".店舗CD =  0 THEN '【全店設定】' "    '店舗CD＝0のものは「全店設定」に名称設定
    xSql = xSql & "      WHEN " & xTableAlias & ".店舗名称 IS NULL AND " & xTableAlias & ".店舗CD <> 0 THEN '' "                '店舗一致無しﾃﾞｰﾀ（本番では出ない）
    xSql = xSql & "      ELSE " & xTableAlias & ".店舗名称 "
    xSql = xSql & "    END AS 店舗名称 "
    xSql = xSql & "  , ｽﾃｰﾀｽ "
    xSql = xSql & "  , ﾒｰｶｰCD "
    xSql = xSql & "  , ﾒｰｶｰ名称 "
    xSql = xSql & "  , " & xTableAlias & ".POS種別 "
    xSql = xSql & "  , ﾌｫｰﾏｯﾄ名称 "
    xSql = xSql & "  , POS機種名 "
    xSql = xSql & "  , 経路CD "
    xSql = xSql & "  , 経路PUTGET種類 "
    xSql = xSql & "  , 経路通信種類 "
    xSql = xSql & "  , 経路設定単位 "
    xSql = xSql & "  , 経路名称 "
    xSql = xSql & "  , 疎通要否 "
    xSql = xSql & "  , 売上実績_時間別 "
    xSql = xSql & "  , 時間別_税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別_単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別_値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別_席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上実績_ﾒﾆｭｰ別 "
    xSql = xSql & "  , ﾒﾆｭｰ別_税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別_TEC売上税抜計算 "
    xSql = xSql & "  , ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , 売上実績_時間別ﾒﾆｭｰ "
    xSql = xSql & "  , 売上実績_客層別 "
    xSql = xSql & "  , 客層別_税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別_単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別_値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別_席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別_TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , 客層別_TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , 客層別_TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , ﾒﾆｭｰ別_TECﾌﾘｰ集計区分 "
    xSql = xSql & "  , 売上実績_時間別客層 "
    xSql = xSql & "  , 売上実績_支払明細 "
    xSql = xSql & "  , 売上実績_値引明細 "
    xSql = xSql & "  , 売上実績_ﾁｹｯﾄ売上 "
    xSql = xSql & "  , ﾁｹｯﾄ_税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上実績_ｸﾚｼﾞｯﾄ売上 "
    xSql = xSql & "  , 売上実績_ﾃｲｸｱｳﾄ売上 "
    xSql = xSql & "  , 売上実績_取消明細 "
    xSql = xSql & "  , 売上実績_売上速報 "
    xSql = xSql & "  , ﾏｽﾀ_店舗ﾒﾆｭｰ "
    xSql = xSql & "  , ﾏｽﾀ_店舗ﾒﾆｭｰ部門 "
    xSql = xSql & "  , ﾏｽﾀ_客層 "
    xSql = xSql & "  , ﾏｽﾀ_売上区分 "
    xSql = xSql & "  , ﾏｽﾀ_値引区分 "
    xSql = xSql & "  , ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 最終集信ﾒｰｶｰCD "
    xSql = xSql & "  , 最終集信ﾒｰｶｰ名称 "
    xSql = xSql & "  , 最終集信POS種別 "
    xSql = xSql & "  , 最終集信ﾌｫｰﾏｯﾄ名称 "
    xSql = xSql & "  , 最終集信日時 "
    xSql = xSql & "  , 集信終了日 "
    xSql = xSql & "  , 行番号 "
    xSql = xSql & "  , 集信履歴対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , ﾏｽﾀ_売上ﾁｹｯﾄ "
    xSql = xSql & "  , ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ "

    xSql = xSql & " FROM ( "

    xSqlSelect = ""
    If aplngConfig = P_CON_CONDITION_CONFIGURED Or aplngConfig = P_CON_CONDITION_RESERVATION Or aplngConfig = P_CON_CONDITION_ALL Then
        Call csOutputLogDebug("afInsertWorkData(kensakuLoad_meisai.asp)", "設定データ取得開始：aplngConfig=" & aplngConfig, agblnDebugMode)
        xSqlSelect = xSqlSelect & afCreateSqlSelectConfiguredData(xParameterList)
        xSqlSelect = xSqlSelect & " UNION ALL "
        xSqlSelect = xSqlSelect & afCreateSqlSelectConfiguredData_Zenten(xParameterList)
    End If

    If aplngConfig = P_CON_CONDITION_NOT_SET Or aplngConfig = P_CON_CONDITION_ALL Then
        Call csOutputLogDebug("afInsertWorkData(kensakuLoad_meisai.asp)", "未設定データ取得開始：aplngConfig=" & aplngConfig, agblnDebugMode)
        If xSqlSelect <> "" Then
            xSqlSelect = xSqlSelect & " UNION ALL "
        End If
        xSqlSelect = xSqlSelect & afCreateSqlSelectNotSet(xParameterList)
    End If

    xSql = xSql & xSqlSelect

    xSql = xSql & ") " & xTableAlias

    '店舗CDのJOIN
    Dim xSqlAdd
    Dim xArray
    Dim xIdx
    Dim xstrTenpoCSV_NotZero
    Dim xstrTenpoCSV_OnlyZero
    If apstrTenpoMulti <> "" And apstrTenpoMulti <> "-1" Then
        xSqlAdd = ""
        'Multi（CSV）内に「0」が入っているとcfGetSelectedTenpoSubQuery_Paramで強制的に「全店」指定になるので切り分け
        xstrTenpoCSV_NotZero = ""
        xstrTenpoCSV_OnlyZero = ""
        xArray = Split(apstrTenpoMulti, ",")
        For xIdx = 0 To UBound(xArray)
            If xArray(xIdx) = "0" Then
                xstrTenpoCSV_OnlyZero = xArray(xIdx)
            Else
                If xstrTenpoCSV_NotZero <> "" Then
                   xstrTenpoCSV_NotZero = xstrTenpoCSV_NotZero & "," 
                End If
                xstrTenpoCSV_NotZero = xstrTenpoCSV_NotZero & xArray(xIdx)
            End If
        Next        

        '指定がある時点でJOIN確定
        xSql = xSql & " INNER JOIN (" 

        '「0」単独でない場合は、MT_店舗選択表示を見る
        If xstrTenpoCSV_NotZero <> "" Then
            xSqlAdd = xSqlAdd & " SELECT "
            xSqlAdd = xSqlAdd & "   M_店舗.企業CD "
            xSqlAdd = xSqlAdd & "   , M_店舗.店舗CD "
            xSqlAdd = xSqlAdd & "   , M_店舗.店舗CD AS 表示順 "
            xSqlAdd = xSqlAdd & "   , M_店舗.店舗名称 "
            xSqlAdd = xSqlAdd & "   , M_店舗.店舗区分 "
            xSqlAdd = xSqlAdd & " FROM M_店舗 WITH(NOLOCK) "
		    xSqlAdd = xSqlAdd & " WHERE M_店舗.企業CD = ? "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
		    xSqlAdd = xSqlAdd & "   AND M_店舗.店舗CD IN ("
		    xArray = Split(xstrTenpoCSV_NotZero, ",")
		    For xIdx = 0 To UBound(xArray)
			    If xIdx = 0 Then
				    xSqlAdd = xSqlAdd & "?"
			    Else
				    xSqlAdd = xSqlAdd & ", ?"
			    End If
			    Call xParameterList.AddNumeric(xArray(xIdx), 4, 0)		'店舗CD…Numeric(4, 0)
		    Next
		    xSqlAdd = xSqlAdd & ")"
        End If

        '「0」が含まれる場合は、全店設定も追加
        If xstrTenpoCSV_OnlyZero <> "" Then
            If xSqlAdd <> "" Then
                xSqlAdd = xSqlAdd & " UNION ALL "
            End If
            xSqlAdd = xSqlAdd & " SELECT "
            xSqlAdd = xSqlAdd & "   ? AS 企業CD "
            xSqlAdd = xSqlAdd & "   , 0 AS 店舗CD "
            xSqlAdd = xSqlAdd & "   , 0 AS 表示順 "
            xSqlAdd = xSqlAdd & "   , '全店設定' AS 店舗名称 "
            xSqlAdd = xSqlAdd & "   , 0 AS 店舗区分 "
            Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
        End If

        xSql = xSql & xSqlAdd
        xSql = xSql& " ) AS WK_EXISTS "
        xSql = xSql & "   ON WK_EXISTS.企業CD = " & xTableAlias & ".企業CD "
        xSql = xSql & "  AND WK_EXISTS.店舗CD = " & xTableAlias & ".店舗CD "
    End If

    'M_企業修正のJOIN
    xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK) "
    xSql = xSql & "    ON " & xTableAlias & ".企業CD = M_企業修正.企業CD "

    'SELECTのWHERE作成
    xSql = xSql & afCreateSqlWhere(xTableAlias, xParameterList)

    '企業のみの場合、GROUPBYで「企業、POS種別」に絞り込む
    If aplngYouto = P_CON_YOUTO_KIGYO Then
        xSql = afCreateSqlKigyoOnly(xSql)
    End If

    'SELECT句とINSERT句を接続
    xSql = xSqlInsert & xSql

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkData(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkData = True
    Case Else
        'SQL_NG
        afInsertWorkData = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afCreateSqlSelectConfiguredData(byRef rParameterList)
'************************************************************************
'*  関数名      : afCreateSqlSelectConfiguredData
'*  機能概要    : 登録データの取得のSQL作成（１．設定済みデータ（全店準拠を除く））
'*  引数        : byRef：rParameterList：パラメタ
'*  戻り値      : SQL文（SELECT～FROM）：正常時、""：エラー時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************

    afCreateSqlSelectConfiguredData = ""

    Dim xSql
    Dim xSqlAdd
    Dim xDBResult

    Dim xSqlSelect
    Dim xSqlWhere
    Dim xSqlFrom

    Dim xstrTorikomiAliasUnique
    Dim xstrTorikomiAliasCommon
    Dim xstrTorikomiAliasUnique_Detail
    Dim xstrTorikomiAliasCommon_Detail

    xSqlSelect     = ""
    xSqlFrom       = ""

    xstrTorikomiAliasUnique = "TBL_取込UNIQUE"
    xstrTorikomiAliasCommon = "TBL_取込COMMON"
    xstrTorikomiAliasUnique_Detail = "TBL_取込UNIQUE詳細"
    xstrTorikomiAliasCommon_Detail = "TBL_取込COMMON詳細"

    'SQL文(件数取得)

    '【SQL文作成（SELECT）】
    xSqlSelect = ""
    xSqlSelect = xSqlSelect & "SELECT "
    xSqlSelect = xSqlSelect & "    ? AS SESSIONID "
    xSqlSelect = xSqlSelect & "  , ? AS 作成日時 "
    xSqlSelect = xSqlSelect & "  , ? AS サーバー名 "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    xSqlSelect = xSqlSelect & "  , TBL_管理.企業CD "
    xSqlSelect = xSqlSelect & "  , TBL_管理.店舗CD "
    xSqlSelect = xSqlSelect & "  , M_企業.企業名称 "
    xSqlSelect = xSqlSelect & "  , M_店舗.店舗名称 "
    xSqlSelect = xSqlSelect & "  , CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_PUT & " THEN 1 " 'PUTの場合、設定があれば「1：設定済み」でOK
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.設定単位 = " & P_CON_CONFIG_BY_TENPO & " AND TBL_管理.店舗CD = 0 THEN 1 "  'GETで経路設定が「店舗単位」で売上自体が「全店設定」データの場合、「1：設定済み」（通信不要のため保留はない）
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.設定単位 = " & P_CON_CONFIG_NOT_SET & " THEN 1 "                                     'GETで設定無し（フードアドレスなど）の場合、「1：設定済み」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_FTP & " AND ISNULL(TBL_疎通FTP.企業CD, 0) <> 0 THEN 1 " 'GETでFTPの場合、FTP設定があれば「1：設定済み」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_FTP & " AND ISNULL(TBL_疎通FTP.企業CD, 0) =  0 THEN 2 " 'GETでFTPの場合、FTP設定がなければ「2：保留」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_AIRTRIQ & " AND ISNULL(TBL_疎通AIRTRIQ.企業CD, 0) <> 0 THEN 1 " 'GETでAirTriqの場合、AirTriq設定があれば「1：設定済み」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_AIRTRIQ & " AND ISNULL(TBL_疎通AIRTRIQ.企業CD, 0) =  0 THEN 2 " 'GETでAirTriqの場合、AirTriq設定がなければ「2：保留」
    xSqlSelect = xSqlSelect & "         ELSE 1 " 
    xSqlSelect = xSqlSelect & "    END AS ｽﾃｰﾀｽ " 
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.ﾒｰｶｰCD, 0) AS ﾒｰｶｰCD "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_ﾒｰｶｰ.ﾒｰｶｰ名称, '') AS ﾒｰｶｰ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_管理.POS種別, -1) AS POS種別 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称, '') AS ﾌｫｰﾏｯﾄ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.POS機種名, '') AS POS機種名 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.経路CD, 0) AS 経路CD "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.PUTGET種類, 0) AS 経路PUTGET種類 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.通信種類, 0) AS 経路通信種類 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.設定単位, 0) AS 経路設定単位 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.経路名称, '') AS 経路名称 "
    xSqlSelect = xSqlSelect & "  , CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.設定単位 <> " & P_CON_CONFIG_NOT_SET & " THEN 1 " 
    xSqlSelect = xSqlSelect & "         ELSE 0 "
    xSqlSelect = xSqlSelect & "    END AS 疎通要否 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "時間別取込ﾌﾗｸﾞ", "時間別取込ﾌﾗｸﾞ") & " AS 売上実績_時間別 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "時間別税抜ﾌﾗｸﾞ", "時間別税抜ﾌﾗｸﾞ") & " AS 時間別_税抜ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "時間別単品値引ﾌﾗｸﾞ", "時間別単品値引ﾌﾗｸﾞ") & " AS 時間別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "時間別値引ﾌﾗｸﾞ", "時間別値引ﾌﾗｸﾞ") & " AS 時間別_値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "時間別席料ﾌﾗｸﾞ", "時間別席料ﾌﾗｸﾞ") & " AS 時間別_席料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ", "時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ") & " AS 時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "

    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "ﾒﾆｭｰ別取込ﾌﾗｸﾞ", "ﾒﾆｭｰ別取込ﾌﾗｸﾞ") & " AS 売上実績_ﾒﾆｭｰ別 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "ﾒﾆｭｰ別税ﾌﾗｸﾞ", "ﾒﾆｭｰ別税ﾌﾗｸﾞ") & " AS ﾒﾆｭｰ別_税ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ", "ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ") & " AS ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "TEC売上税抜計算", "TEC売上税抜計算") & " AS ﾒﾆｭｰ別_TEC売上税抜計算 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "TEC売上税抜計算端数処理区分", "TEC売上税抜計算端数処理区分") & " AS ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分 "

    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ", "時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ") & " AS 売上実績_時間別ﾒﾆｭｰ "

    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "客層別取込ﾌﾗｸﾞ", "客層別取込ﾌﾗｸﾞ") & " AS 売上実績_客層別 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "客層別税ﾌﾗｸﾞ", "客層別税ﾌﾗｸﾞ") & " AS 客層別_税ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "客層別単品値引ﾌﾗｸﾞ", "客層別単品値引ﾌﾗｸﾞ") & " AS 客層別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "客層別値引ﾌﾗｸﾞ", "客層別値引ﾌﾗｸﾞ") & " AS 客層別_値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "客層別席料ﾌﾗｸﾞ", "客層別席料ﾌﾗｸﾞ") & " AS 客層別_席料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ", "客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ") & " AS 客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "TECﾌﾘｰ1集計区分", "TECﾌﾘｰ1集計区分") & " AS 客層別_TECﾌﾘｰ1集計区分 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "TECﾌﾘｰ2集計区分", "TECﾌﾘｰ2集計区分") & " AS 客層別_TECﾌﾘｰ2集計区分 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "TECﾌﾘｰ3集計区分", "TECﾌﾘｰ3集計区分") & " AS 客層別_TECﾌﾘｰ3集計区分 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "TECﾒﾆｭｰ別ﾌﾘｰ集計区分", "TECﾒﾆｭｰ別ﾌﾘｰ集計区分") & " AS ﾒﾆｭｰ別_TECﾌﾘｰ集計区分 "

    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "時間別客層取込ﾌﾗｸﾞ", "時間別客層取込ﾌﾗｸﾞ") & " AS 売上実績_時間別客層 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "支払明細取込ﾌﾗｸﾞ", "支払明細取込ﾌﾗｸﾞ") & " AS 売上実績_支払明細 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "値引明細取込ﾌﾗｸﾞ", "値引明細取込ﾌﾗｸﾞ") & " AS 売上実績_値引明細 "

    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "ﾁｹｯﾄ売上取込ﾌﾗｸﾞ", "ﾁｹｯﾄ売上取込ﾌﾗｸﾞ") & " AS 売上実績_ﾁｹｯﾄ売上 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "ﾁｹｯﾄ税抜ﾌﾗｸﾞ", "ﾁｹｯﾄ税抜ﾌﾗｸﾞ") & " AS ﾁｹｯﾄ_税抜ﾌﾗｸﾞ "

    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ", "ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ") & " AS 売上実績_ｸﾚｼﾞｯﾄ売上 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "INOUT取込ﾌﾗｸﾞ", "INOUT取込ﾌﾗｸﾞ") & " AS 売上実績_ﾃｲｸｱｳﾄ売上 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "取消明細取込ﾌﾗｸﾞ", "取消明細取込ﾌﾗｸﾞ") & " AS 売上実績_取消明細 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "売上速報取込ﾌﾗｸﾞ", "売上速報取込ﾌﾗｸﾞ") & " AS 売上実績_売上速報 "

    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ", "ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_店舗ﾒﾆｭｰ "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ", "ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_店舗ﾒﾆｭｰ部門 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "客層ﾏｽﾀ取込ﾌﾗｸﾞ", "客層ﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_客層 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "売上区分ﾏｽﾀ取込ﾌﾗｸﾞ", "売上区分ﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_売上区分 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "値引区分ﾏｽﾀ取込ﾌﾗｸﾞ", "値引区分ﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_値引区分 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ", "ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社 "

    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "poscube軽減税率対応ﾌﾗｸﾞ", "poscube軽減税率対応ﾌﾗｸﾞ") & " AS poscube軽減税率対応ﾌﾗｸﾞ "

    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾒｰｶｰ.ﾒｰｶｰCD, 0)        AS 最終集信ﾒｰｶｰCD "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾒｰｶｰ.ﾒｰｶｰ名称, '')     AS 最終集信ﾒｰｶｰ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_履歴.POS種別, -1)           AS 最終集信POS種別 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称, '') AS 最終集信ﾌｫｰﾏｯﾄ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_履歴.取込日時, '')         AS 最終集信日時 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.集信終了日, '')       AS 集信終了日 "
    xSqlSelect = xSqlSelect & "  , 0                                     AS 行番号 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_ﾌｫｰﾏｯﾄ.集信履歴対応ﾌﾗｸﾞ, 0) AS 集信履歴対応ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付, '9999/99/99') AS ASPITﾃﾞｰﾀ終了日付 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "売上日判断基準日時", "売上日判断基準日時") & " AS 売上日判断基準日時 "
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ", "売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_売上ﾁｹｯﾄ " 'TO-DO
    xSqlSelect = xSqlSelect & "  , " & afCreateCase(xstrTorikomiAliasUnique, xstrTorikomiAliasCommon, "ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ", "ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ") & " AS ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ" 'TO-DO
    xSqlSelect = xSqlSelect & "  , " & afCreateCaseDetail(xstrTorikomiAliasUnique_Detail, xstrTorikomiAliasCommon_Detail, "日報単品値割引ﾌﾗｸﾞ", "日報単品値割引ﾌﾗｸﾞ") & " AS 日報単品値割引ﾌﾗｸﾞ "
    
    '【SQL文作成（FROM）】
    xSqlFrom = ""
    '主となるテーブルの取得（M_売上ﾃﾞｰﾀ取込管理および類似（NECI、端末番号企業店舗変換、ｼｽﾃﾑ連携企業変換）のテーブル）
    xSqlFrom = xSqlFrom & " FROM (" & afCreateSql_FourTablesUnionAll("TBL_WORK") & " ) TBL_管理 "

    '主となるテーブルに対するJOIN（付加テーブルとマスタ情報の連結）
    xSqlFrom = xSqlFrom & " LEFT JOIN M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_管理.企業CD = TBL_付加.企業CD "
    xSqlFrom = xSqlFrom & "   AND TBL_管理.店舗CD = TBL_付加.店舗CD "
    xSqlFrom = xSqlFrom & "   AND TBL_管理.POS種別 = TBL_付加.POS種別 "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_ﾌｫｰﾏｯﾄ WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_管理.POS種別 = TBL_ﾌｫｰﾏｯﾄ.POS種別 "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾒｰｶｰﾌｫｰﾏｯﾄ相関 TBL_相関 WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_ﾌｫｰﾏｯﾄ.POS種別 = TBL_相関.POS種別 "
    xSqlFrom = xSqlFrom & "   AND TBL_付加.POS種別 = TBL_相関.POS種別 "
    xSqlFrom = xSqlFrom & "   AND TBL_付加.ﾒｰｶｰCD = TBL_相関.ﾒｰｶｰCD "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_ﾒｰｶｰ WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.ﾒｰｶｰCD = TBL_ﾒｰｶｰ.ﾒｰｶｰCD "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込集信経路 TBL_経路 WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.経路CD = TBL_経路.経路CD "

    '各設定フラグの値をみて、必須か使用対象か取得
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ " & xstrTorikomiAliasCommon & " WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON " & xstrTorikomiAliasCommon & ".POS種別 = TBL_管理.POS種別 "
    xSqlFrom = xSqlFrom & "  AND " & xstrTorikomiAliasCommon & ".企業CD  = 0 "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ " & xstrTorikomiAliasUnique & " WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON " & xstrTorikomiAliasUnique & ".POS種別 = TBL_管理.POS種別 "
    xSqlFrom = xSqlFrom & "  AND " & xstrTorikomiAliasUnique & ".企業CD  = TBL_管理.企業CD "

    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ " & xstrTorikomiAliasCommon_Detail & " WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON " & xstrTorikomiAliasCommon_Detail & ".POS種別 = TBL_管理.POS種別 "
    xSqlFrom = xSqlFrom & "  AND " & xstrTorikomiAliasCommon_Detail & ".企業CD  = 0  "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ " & xstrTorikomiAliasUnique_Detail & " WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON " & xstrTorikomiAliasUnique_Detail & ".POS種別 = TBL_管理.POS種別 "
    xSqlFrom = xSqlFrom & "  AND " & xstrTorikomiAliasUnique_Detail & ".企業CD  = TBL_管理.企業CD "

    'FTPとAirTriqそれぞれの設定情報をみて、データの有無を取得
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_FTP接続管理 TBL_疎通FTP WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_疎通FTP.企業CD = TBL_付加.企業CD "
    xSqlFrom = xSqlFrom & "  AND TBL_疎通FTP.経路CD = TBL_付加.経路CD "
    '企業単位の場合、店舗CDは「0」固定
    xSqlFrom = xSqlFrom & "  AND TBL_疎通FTP.店舗CD = CASE WHEN TBL_経路.設定単位 = " & P_CON_CONFIG_BY_KIGYO & " THEN 0 ELSE TBL_付加.店舗CD END "
    xSqlFrom = xSqlFrom & " LEFT JOIN Z_AIRTRIQ管理対象 TBL_疎通AIRTRIQ WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_疎通AIRTRIQ.企業CD = TBL_付加.企業CD "
    xSqlFrom = xSqlFrom & "  AND TBL_疎通AIRTRIQ.店舗CD = TBL_付加.店舗CD "
    xSqlFrom = xSqlFrom & "  AND TBL_疎通AIRTRIQ.処理ｸﾞﾙｰﾌﾟ LIKE '1%' "  '1%：localdata、2%：master　両方のデータを作るため、重複しないよう片方のみ取得

    '企業、店舗の連結（店舗は「店舗CD=0」が必要なためLEFTJOIN）
    xSqlFrom = xSqlFrom & " INNER JOIN M_企業 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_管理.企業CD = M_企業.企業CD  "
    xSqlFrom = xSqlFrom & " LEFT JOIN M_店舗 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_管理.企業CD = M_店舗.企業CD  "
    xSqlFrom = xSqlFrom & "   AND TBL_管理.店舗CD = M_店舗.店舗CD  "
    xSqlFrom = xSqlFrom & " LEFT JOIN M_店舗詳細 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_管理.企業CD = M_店舗詳細.企業CD  "
    xSqlFrom = xSqlFrom & "   AND TBL_管理.店舗CD = M_店舗詳細.店舗CD "

    '集信履歴の連結
    xSqlFrom = xSqlFrom & " LEFT JOIN (" & afCreateSql_LatestShushinInfo & ") TBL_履歴 "
    xSqlFrom = xSqlFrom & "   ON TBL_管理.企業CD = TBL_履歴.企業CD  "
    xSqlFrom = xSqlFrom & "   AND TBL_管理.店舗CD = TBL_履歴.店舗CD  "

    '集信履歴に対するJOIN（マスタ情報の連結）
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_集信ﾌｫｰﾏｯﾄ WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_履歴.POS種別 = TBL_集信ﾌｫｰﾏｯﾄ.POS種別  "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_集信ﾒｰｶｰ WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_履歴.ﾒｰｶｰCD = TBL_集信ﾒｰｶｰ.ﾒｰｶｰCD "

    afCreateSqlSelectConfiguredData = xSqlSelect & xSqlFrom

End Function


Function afCreateSqlSelectConfiguredData_Zenten(byRef rParameterList)
'************************************************************************
'*  関数名      : afCreateSqlSelectConfiguredData_Zenten
'*  機能概要    : 登録データの取得（２．設定済みデータ（全店準拠のみ））
'*  引数        : byRef rParameterList：パラメタ
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    afCreateSqlSelectConfiguredData_Zenten = ""

    Dim xSql
    Dim xSqlAdd
    Dim xDBResult

    Dim xSqlSelect
    Dim xSqlWhere
    Dim xSqlFrom

    xSqlSelect     = ""
    xSqlFrom       = ""

    'SQL文(件数取得)

    '【SQL文作成（SELECT）】
    xSqlSelect = ""
    xSqlSelect = xSqlSelect & "SELECT "
    xSqlSelect = xSqlSelect & "    ? AS SESSIONID "
    xSqlSelect = xSqlSelect & "  , ? AS 作成日時 "
    xSqlSelect = xSqlSelect & "  , ? AS サーバー名 "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    xSqlSelect = xSqlSelect & "  , TBL_付加.企業CD "
    xSqlSelect = xSqlSelect & "  , TBL_付加.店舗CD "
    xSqlSelect = xSqlSelect & "  , M_企業.企業名称 "
    xSqlSelect = xSqlSelect & "  , M_店舗.店舗名称 "

    xSqlSelect = xSqlSelect & "  , CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_PUT & " THEN " & P_CON_STATUS_FOLLOW_ZENTEN & " " 'PUTの場合、設定があれば「全店準拠」でOK
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.設定単位 = " & P_CON_CONFIG_NOT_SET & " THEN " & P_CON_STATUS_FOLLOW_ZENTEN & " "                                                'GETで設定無し（フードアドレスなど）の場合、「3：全店準拠」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_FTP & " AND ISNULL(TBL_疎通FTP.企業CD, 0) <> 0 THEN " & P_CON_STATUS_FOLLOW_ZENTEN & " "            'GETでFTPの場合、FTP設定があれば「3：全店準拠」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_FTP & " AND ISNULL(TBL_疎通FTP.企業CD, 0) =  0 THEN " & P_CON_STATUS_ZENTEN_RESERVE & " "           'GETでFTPの場合、FTP設定がなければ「4：全店準拠の保留」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_AIRTRIQ & " AND ISNULL(TBL_疎通AIRTRIQ.企業CD, 0) <> 0 THEN " & P_CON_STATUS_FOLLOW_ZENTEN & " "    'GETでAirTriqの場合、AirTriq設定があれば「3：全店準拠」
    xSqlSelect = xSqlSelect & "         WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.通信種類 = " & P_CON_TSUSHIN_AIRTRIQ & " AND ISNULL(TBL_疎通AIRTRIQ.企業CD, 0) =  0 THEN " & P_CON_STATUS_ZENTEN_RESERVE & " "   'GETでAirTriqの場合、AirTriq設定がなければ「4：全店準拠の保留」
    xSqlSelect = xSqlSelect & "         ELSE " & P_CON_STATUS_FOLLOW_ZENTEN & " " 
    xSqlSelect = xSqlSelect & "    END AS ｽﾃｰﾀｽ " 

    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.ﾒｰｶｰCD, 0) AS ﾒｰｶｰCD "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_ﾒｰｶｰ.ﾒｰｶｰ名称, '') AS ﾒｰｶｰ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.POS種別, -1) AS POS種別 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称, '') AS ﾌｫｰﾏｯﾄ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.POS機種名, '') AS POS機種名 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.経路CD, 0) AS 経路CD "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.PUTGET種類, 0) AS 経路PUTGET種類 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.通信種類, 0) AS 経路通信種類 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.設定単位, 0) AS 経路設定単位 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_経路.経路名称, '') AS 経路名称 "
    xSqlSelect = xSqlSelect & "  , CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND TBL_経路.設定単位 <> " & P_CON_CONFIG_NOT_SET & " THEN 1 " 
    xSqlSelect = xSqlSelect & "         ELSE 0 "
    xSqlSelect = xSqlSelect & "    END AS 疎通要否 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_時間別 "
    xSqlSelect = xSqlSelect & "  , NULL AS 時間別_税抜ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 時間別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 時間別_値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 時間別_席料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_ﾒﾆｭｰ別 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾒﾆｭｰ別_税ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾒﾆｭｰ別_TEC売上税抜計算 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_時間別ﾒﾆｭｰ "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_客層別 "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_税ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_席料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_TECﾌﾘｰ1集計区分 "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_TECﾌﾘｰ2集計区分 "
    xSqlSelect = xSqlSelect & "  , NULL AS 客層別_TECﾌﾘｰ3集計区分 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾒﾆｭｰ別_TECﾌﾘｰ集計区分 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_時間別客層 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_支払明細 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_値引明細 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_ﾁｹｯﾄ売上 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾁｹｯﾄ_税抜ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_ｸﾚｼﾞｯﾄ売上 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_ﾃｲｸｱｳﾄ売上 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_取消明細 "
    xSqlSelect = xSqlSelect & "  , NULL AS 売上実績_売上速報 "

    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_店舗ﾒﾆｭｰ "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_店舗ﾒﾆｭｰ部門 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_客層 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_売上区分 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_値引区分 "
    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社 "

    xSqlSelect = xSqlSelect & "  , NULL AS poscube軽減税率対応ﾌﾗｸﾞ "

    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾒｰｶｰ.ﾒｰｶｰCD, 0)        AS 最終集信ﾒｰｶｰCD "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾒｰｶｰ.ﾒｰｶｰ名称, '')     AS 最終集信ﾒｰｶｰ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_履歴.POS種別, -1)           AS 最終集信POS種別 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称, '') AS 最終集信ﾌｫｰﾏｯﾄ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_履歴.取込日時, '')         AS 最終集信日時 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_付加.集信終了日, '')       AS 集信終了日 "
    xSqlSelect = xSqlSelect & "  , 0                                     AS 行番号 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_ﾌｫｰﾏｯﾄ.集信履歴対応ﾌﾗｸﾞ, 0) AS 集信履歴対応ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付, '9999/99/99') AS ASPITﾃﾞｰﾀ終了日付 "
    
    xSqlSelect = xSqlSelect & "  , NULL AS 売上日判断基準日時 " 
    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_売上ﾁｹｯﾄ " 'TO-DO
    xSqlSelect = xSqlSelect & "  , NULL AS ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "  'TO-DO
    xSqlSelect = xSqlSelect & "  , NULL AS 日報単品値割引ﾌﾗｸﾞ " 

    '【SQL文作成（FROM）】
    xSqlFrom = ""
    '主となるテーブルの取得（M_売上ﾃﾞｰﾀ取込管理_付加情報）
    xSqlFrom = xSqlFrom & " FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "

    '主となるテーブルに対するJOIN（マスタ情報の連結）
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_ﾌｫｰﾏｯﾄ WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.POS種別 = TBL_ﾌｫｰﾏｯﾄ.POS種別 "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_ﾒｰｶｰ WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.ﾒｰｶｰCD = TBL_ﾒｰｶｰ.ﾒｰｶｰCD "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込集信経路 TBL_経路 WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.経路CD = TBL_経路.経路CD "

    '企業、店舗の連結（店舗は「店舗CD=0」が必要なためLEFTJOIN）
    xSqlFrom = xSqlFrom & " INNER JOIN M_企業 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.企業CD = M_企業.企業CD  "
    xSqlFrom = xSqlFrom & " LEFT JOIN M_店舗 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.企業CD = M_店舗.企業CD  "
    xSqlFrom = xSqlFrom & "   AND TBL_付加.店舗CD = M_店舗.店舗CD  "
    xSqlFrom = xSqlFrom & " LEFT JOIN M_店舗詳細 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.企業CD = M_店舗詳細.企業CD  "
    xSqlFrom = xSqlFrom & "   AND TBL_付加.店舗CD = M_店舗詳細.店舗CD "

    'FTPとAirTriqそれぞれの設定情報をみて、データの有無を取得
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_FTP接続管理 TBL_疎通FTP WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_疎通FTP.企業CD = TBL_付加.企業CD "
    xSqlFrom = xSqlFrom & "  AND TBL_疎通FTP.経路CD = TBL_付加.経路CD "
    '企業単位の場合、店舗CDは「0」固定
    xSqlFrom = xSqlFrom & "  AND TBL_疎通FTP.店舗CD = CASE WHEN TBL_経路.設定単位 = " & P_CON_CONFIG_BY_KIGYO & " THEN 0 ELSE TBL_付加.店舗CD END "
    xSqlFrom = xSqlFrom & " LEFT JOIN Z_AIRTRIQ管理対象 TBL_疎通AIRTRIQ WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "   ON TBL_疎通AIRTRIQ.企業CD = TBL_付加.企業CD "
    xSqlFrom = xSqlFrom & "  AND TBL_疎通AIRTRIQ.店舗CD = TBL_付加.店舗CD "
    xSqlFrom = xSqlFrom & "  AND TBL_疎通AIRTRIQ.処理ｸﾞﾙｰﾌﾟ LIKE '1%' "  '1%：localdata、2%：master　両方のデータを作るため、重複しないよう片方のみ取得

    '集信履歴の連結
    xSqlFrom = xSqlFrom & " LEFT JOIN (" & afCreateSql_LatestShushinInfo & ") TBL_履歴 "
    xSqlFrom = xSqlFrom & "   ON TBL_付加.企業CD = TBL_履歴.企業CD  "
    xSqlFrom = xSqlFrom & "   AND TBL_付加.店舗CD = TBL_履歴.店舗CD  "

    '集信履歴に対するJOIN（マスタ情報の連結）
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_集信ﾌｫｰﾏｯﾄ WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_履歴.POS種別 = TBL_集信ﾌｫｰﾏｯﾄ.POS種別  "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_集信ﾒｰｶｰ WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_履歴.ﾒｰｶｰCD = TBL_集信ﾒｰｶｰ.ﾒｰｶｰCD "

    'WHERE句（TBL_管理に登録されているﾃﾞｰﾀの除外（すでに「登録済みデータ」として抽出しているため）
    xSqlWhere = ""
    xSqlWhere = xSqlWhere & " WHERE NOT EXISTS ( " 
    xSqlWhere = xSqlWhere & "   SELECT * FROM (" & afCreateSql_FourTablesUnionAll("TBL_WORK") & " ) TBL_管理 "
    xSqlWhere = xSqlWhere & "   WHERE TBL_管理.企業CD = TBL_付加.企業CD "
    xSqlWhere = xSqlWhere & "     AND TBL_管理.店舗CD = TBL_付加.店舗CD "
    xSqlWhere = xSqlWhere & "     AND TBL_管理.POS種別 = TBL_付加.POS種別 "
    xSqlWhere = xSqlWhere & " ) "

    afCreateSqlSelectConfiguredData_Zenten = xSqlSelect & xSqlFrom & xSqlWhere

End Function

Function afCreateSqlSelectNotSet(byRef rParameterList)
'************************************************************************
'*  関数名      : afCreateSqlSelectNotSet
'*  機能概要    : 登録データの取得（３．未設定データ）
'*  引数        : byRef rParameterList：パラメタ
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    afCreateSqlSelectNotSet= ""

    Dim xSql
    Dim xSqlAdd
    Dim xDBResult

    Dim xSqlSelect
    Dim xSqlWhere
    Dim xSqlFrom

    xSqlSelect     = ""
    xSqlFrom       = ""

    'SQL文(件数取得)

    '【SQL文作成（SELECT）】
    xSqlSelect = ""
    xSqlSelect = xSqlSelect & "SELECT "
    xSqlSelect = xSqlSelect & "    ? AS SESSIONID "
    xSqlSelect = xSqlSelect & "  , ? AS 作成日時 "
    xSqlSelect = xSqlSelect & "  , ? AS サーバー名 "
    Call rParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call rParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call rParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    xSqlSelect = xSqlSelect & "  , M_店舗.企業CD "
    xSqlSelect = xSqlSelect & "  , M_店舗.店舗CD "
    xSqlSelect = xSqlSelect & "  , M_企業.企業名称 "
    xSqlSelect = xSqlSelect & "  , M_店舗.店舗名称 "
    xSqlSelect = xSqlSelect & "  , " & P_CON_STATUS_NOT_SET & " AS ｽﾃｰﾀｽ " 
    xSqlSelect = xSqlSelect & "  , 0 AS ﾒｰｶｰCD "
    xSqlSelect = xSqlSelect & "  , '' AS ﾒｰｶｰ名称 "
    xSqlSelect = xSqlSelect & "  , -1 AS POS種別 "
    xSqlSelect = xSqlSelect & "  , '' AS ﾌｫｰﾏｯﾄ名称 "
    xSqlSelect = xSqlSelect & "  , '' AS POS機種名 "
    xSqlSelect = xSqlSelect & "  , 0 AS 経路CD "
    xSqlSelect = xSqlSelect & "  , 0 AS 経路PUTGET種類 "
    xSqlSelect = xSqlSelect & "  , 0 AS 経路通信種類 "
    xSqlSelect = xSqlSelect & "  , 0 AS 経路設定単位 "
    xSqlSelect = xSqlSelect & "  , '' AS 経路名称 "
    xSqlSelect = xSqlSelect & "  , 0 AS 疎通要否 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_時間別 "
    xSqlSelect = xSqlSelect & "  , 0 AS 時間別_税抜ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 時間別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 時間別_値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 時間別_席料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_ﾒﾆｭｰ別 "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾒﾆｭｰ別_税ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾒﾆｭｰ別_TEC売上税抜計算 "
    xSqlSelect = xSqlSelect & "  , 1 AS ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_時間別ﾒﾆｭｰ "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_客層別 "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_税ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_単品値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_値引ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_席料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_TECﾌﾘｰ1集計区分 "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_TECﾌﾘｰ2集計区分 "
    xSqlSelect = xSqlSelect & "  , 0 AS 客層別_TECﾌﾘｰ3集計区分 "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾒﾆｭｰ別_TECﾌﾘｰ集計区分 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_時間別客層 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_支払明細 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_値引明細 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_ﾁｹｯﾄ売上 "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾁｹｯﾄ_税抜ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_ｸﾚｼﾞｯﾄ売上 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_ﾃｲｸｱｳﾄ売上 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_取消明細 "
    xSqlSelect = xSqlSelect & "  , 0 AS 売上実績_売上速報 "

    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_店舗ﾒﾆｭｰ "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_店舗ﾒﾆｭｰ部門 "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_客層 "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_売上区分 "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_値引区分 "
    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社 "

    xSqlSelect = xSqlSelect & "  , 0 AS poscube軽減税率対応ﾌﾗｸﾞ "

    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾒｰｶｰ.ﾒｰｶｰCD, 0)        AS 最終集信ﾒｰｶｰCD "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾒｰｶｰ.ﾒｰｶｰ名称, '')     AS 最終集信ﾒｰｶｰ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_履歴.POS種別, -1)           AS 最終集信POS種別 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_集信ﾌｫｰﾏｯﾄ.ﾌｫｰﾏｯﾄ名称, '') AS 最終集信ﾌｫｰﾏｯﾄ名称 "
    xSqlSelect = xSqlSelect & "  , ISNULL(TBL_履歴.取込日時, '')         AS 最終集信日時 "
    xSqlSelect = xSqlSelect & "  , ''                                    AS 集信終了日 "
    xSqlSelect = xSqlSelect & "  , 0                                     AS 行番号 "
    xSqlSelect = xSqlSelect & "  , 0                                     AS 集信履歴対応ﾌﾗｸﾞ "
    xSqlSelect = xSqlSelect & "  , ISNULL(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付, '9999/99/99') AS ASPITﾃﾞｰﾀ終了日付 "

    xSqlSelect = xSqlSelect & "  , 0 AS 売上日判断基準日時 " 
    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_売上ﾁｹｯﾄ " 'TO-DO
    xSqlSelect = xSqlSelect & "  , 0 AS ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ " 'TO-DO
    xSqlSelect = xSqlSelect & "  , 0 AS 日報単品値割引ﾌﾗｸﾞ "


    '【SQL文作成（FROM）】
    xSqlFrom = ""
    '主となるテーブルの取得（M_店舗）
    xSqlFrom = xSqlFrom & " FROM M_店舗 WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & " INNER JOIN M_売上基本 WITH(NOLOCK) "
    xSqlFrom = xSqlFrom & "    ON M_売上基本.企業CD = M_店舗.企業CD "

    '集信履歴の連結
    xSqlFrom = xSqlFrom & " LEFT JOIN (" & afCreateSql_LatestShushinInfo & ") TBL_履歴 "
    xSqlFrom = xSqlFrom & "   ON M_店舗.企業CD = TBL_履歴.企業CD  "
    xSqlFrom = xSqlFrom & "   AND M_店舗.店舗CD = TBL_履歴.店舗CD  "

    '集信履歴に対するJOIN（マスタ情報の連結）
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_集信ﾌｫｰﾏｯﾄ WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_履歴.POS種別 = TBL_集信ﾌｫｰﾏｯﾄ.POS種別  "
    xSqlFrom = xSqlFrom & " LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_集信ﾒｰｶｰ WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON TBL_履歴.ﾒｰｶｰCD = TBL_集信ﾒｰｶｰ.ﾒｰｶｰCD "

    '企業、店舗の連結（店舗は「店舗CD=0」が必要なためLEFTJOIN）
    xSqlFrom = xSqlFrom & " INNER JOIN M_企業 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON M_店舗.企業CD = M_企業.企業CD  "
    xSqlFrom = xSqlFrom & " LEFT JOIN M_店舗詳細 WITH(NOLOCK)  "
    xSqlFrom = xSqlFrom & "   ON M_店舗.企業CD = M_店舗詳細.企業CD  "
    xSqlFrom = xSqlFrom & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD "

    'WHERE句
    xSqlWhere = ""
    xSqlWhere = xSqlWhere & " WHERE "

    'M_売上ﾃﾞｰﾀ取込管理を含めた４テーブルに登録済みのデータ除外
    xSqlWhere = xSqlWhere & " NOT EXISTS ( " 
    xSqlWhere = xSqlWhere & "   SELECT * FROM (" & afCreateSql_FourTablesUnionAll("TBL_WORK") & " ) TBL_管理 "
    xSqlWhere = xSqlWhere & "   WHERE TBL_管理.企業CD = M_店舗.企業CD "
    xSqlWhere = xSqlWhere & "     AND TBL_管理.店舗CD = M_店舗.店舗CD "
    xSqlWhere = xSqlWhere & " ) "

    'M_売上ﾃﾞｰﾀ取込管理_付加情報に登録済みデータの除外
    xSqlWhere = xSqlWhere & " AND NOT EXISTS ( " 
    xSqlWhere = xSqlWhere & "   SELECT * FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSqlWhere = xSqlWhere & "   WHERE TBL_付加.企業CD = M_店舗.企業CD "
    xSqlWhere = xSqlWhere & "     AND TBL_付加.店舗CD = M_店舗.店舗CD "
    xSqlWhere = xSqlWhere & " ) "

    afCreateSqlSelectNotSet = xSqlSelect & xSqlFrom & xSqlWhere

End Function


Function afCreateCase(byVal vstrTblUnique, byVal vstrTblCommon, byVal vstrConfigCol, byVal vstrSetupCol)
'************************************************************************
'*  関数名      : afCreateCase
'*  機能概要    : ﾌﾗｸﾞを見てSELECT句の「CASE」部分を作成（CASE～ENDまで）
'*  引数        : byVal：vstrTblUnique  ：「企業CD＝自企業」の設定値JOIN別名
'*                byVal：vstrTblCommon  ：「企業CD＝０」の設定値JOIN別名
'*                byVal：vstrConfigCol  ：実際に見る、設定側（MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ）のﾌﾗｸﾞ項目名
'*                byVal：vstrSetupCol   ：実際に見る、設定したﾌﾗｸﾞ（３テーブルのUNION）項目名
'*  戻り値      : WHERE句:正常時、"":異常時
'*  備考        : 本ファイル内使用専用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    afCreateCase = ""
    Dim xSql
    'WHEN側が「マスタに設定されたﾌﾗｸﾞの値（0：取扱対象外、1：取扱対象、2：必須）」
    'THEN側が「検索テーブルに入れるｽﾃｰﾀｽの値（0：不要、1：必要、2：必須、9：空白）」
    xSql = xSql & " CASE ISNULL(" & vstrTblUnique & "." & vstrConfigCol & ", ISNULL(" & vstrTblCommon & "." & vstrConfigCol & ", 0)) "
    xSql = xSql & " WHEN " & P_CON_MASTER_NOT_COVERED & " THEN " & P_CON_KUBUN_NOT_COVERED & " "
    xSql = xSql & " WHEN " & P_CON_MASTER_SELECTABLE  & " THEN TBL_管理." & vstrSetupCol  & " "
    xSql = xSql & " WHEN " & P_CON_MASTER_ESSENTIAL   & " THEN " & P_CON_KUBUN_ESSENTIAL   & " "
    xSql = xSql & " ELSE        "                               & P_CON_KUBUN_NO_USE      & " "
    xSql = xSql & " END "

    afCreateCase = xSql

End Function


Function afCreateCaseDetail(byVal vstrTblUnique, byVal vstrTblCommon, byVal vstrConfigCol, byVal vstrSetupCol)
'************************************************************************
'*  関数名      : afCreateCase
'*  機能概要    : ﾌﾗｸﾞを見てSELECT句の「CASE」部分を作成（CASE～ENDまで）
'*  引数        : byVal：vstrTblUnique  ：「企業CD＝自企業」の設定値JOIN別名
'*                byVal：vstrTblCommon  ：「企業CD＝０」の設定値JOIN別名
'*                byVal：vstrConfigCol  ：実際に見る、設定側（MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ）のﾌﾗｸﾞ項目名
'*                byVal：vstrSetupCol   ：実際に見る、設定したﾌﾗｸﾞ（３テーブルのUNION）項目名
'*  戻り値      : WHERE句:正常時、"":異常時
'*  備考        : 本ファイル内使用専用
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    afCreateCaseDetail = ""
    Dim xSql
    xSql = ""
    'WHEN側が「マスタに設定されたﾌﾗｸﾞの値、取扱対象外なら」
    'THEN側が「検索テーブルに入れるｽﾃｰﾀｽの値（0：不要、1：必要、2：必須、9：空白）」
    xSql = xSql & " CASE WHEN ISNULL(" & vstrTblUnique & "." & vstrConfigCol & ", 0) + " & vstrTblCommon & "." & vstrConfigCol & " = 0 THEN 9 "
    xSql = xSql & "      ELSE TBL_管理." & vstrSetupCol & " END "

    afCreateCaseDetail = xSql

End Function

Function afCreateSqlKigyoOnly(byVal vstrSql)
'************************************************************************
'*  関数名      : afCreateSqlKigyoOnly
'*  機能概要    : 一覧表示用途が「企業単位」の場合のSQL生成
'*  引数        : byVal：vstrSql  ：元SQL
'*  戻り値      : SQL文
'*  備考        : 本ファイル内使用専用
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    afCreateSqlKigyoOnly = ""
    Dim xSql

    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  SESSIONID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 0 AS 店舗CD "
    xSql = xSql & "  , 企業名称 "
    xSql = xSql & "  , CASE WHEN MIN(店舗CD) = 0 THEN '【全店設定】' ELSE '個別店舗設定' END AS 店舗名称 "
    xSql = xSql & "  , ｽﾃｰﾀｽ "
    xSql = xSql & "  , ﾒｰｶｰCD "
    xSql = xSql & "  , ﾒｰｶｰ名称 "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , ﾌｫｰﾏｯﾄ名称 "
    xSql = xSql & "  , '' AS POS機種名 "
    xSql = xSql & "  , 0 AS 経路CD "
    xSql = xSql & "  , 0 AS 経路PUTGET種類 "
    xSql = xSql & "  , 0 AS 経路通信種類 "
    xSql = xSql & "  , 0 AS 経路設定単位 "
    xSql = xSql & "  , '' AS 経路名称 "
    xSql = xSql & "  , 0 AS 疎通要否 "
    xSql = xSql & "  , 0 AS 売上実績_時間別 "
    xSql = xSql & "  , 0 AS 時間別_税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 時間別_単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 時間別_値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 時間別_席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 売上実績_ﾒﾆｭｰ別 "
    xSql = xSql & "  , 0 AS ﾒﾆｭｰ別_税ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS ﾒﾆｭｰ別_TEC売上税抜計算 "
    xSql = xSql & "  , 1 AS ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , 0 AS 売上実績_時間別ﾒﾆｭｰ "
    xSql = xSql & "  , 0 AS 売上実績_客層別 "
    xSql = xSql & "  , 0 AS 客層別_税ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 客層別_単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 客層別_値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 客層別_席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 客層別_TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , 0 AS 客層別_TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , 0 AS 客層別_TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , 0 AS ﾒﾆｭｰ別_TECﾌﾘｰ集計区分 "
    xSql = xSql & "  , 0 AS 売上実績_時間別客層 "
    xSql = xSql & "  , 0 AS 売上実績_支払明細 "
    xSql = xSql & "  , 0 AS 売上実績_値引明細 "
    xSql = xSql & "  , 0 AS 売上実績_ﾁｹｯﾄ売上 "
    xSql = xSql & "  , 0 AS ﾁｹｯﾄ_税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 売上実績_ｸﾚｼﾞｯﾄ売上 "
    xSql = xSql & "  , 0 AS 売上実績_ﾃｲｸｱｳﾄ売上 "
    xSql = xSql & "  , 0 AS 売上実績_取消明細 "
    xSql = xSql & "  , 0 AS 売上実績_売上速報 "
    xSql = xSql & "  , 0 AS ﾏｽﾀ_店舗ﾒﾆｭｰ "
    xSql = xSql & "  , 0 AS ﾏｽﾀ_店舗ﾒﾆｭｰ部門 "
    xSql = xSql & "  , 0 AS ﾏｽﾀ_客層 "
    xSql = xSql & "  , 0 AS ﾏｽﾀ_売上区分 "
    xSql = xSql & "  , 0 AS ﾏｽﾀ_値引区分 "
    xSql = xSql & "  , 0 AS ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社 "
    xSql = xSql & "  , 0 AS poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 0 AS 最終集信ﾒｰｶｰCD "
    xSql = xSql & "  , '' AS 最終集信ﾒｰｶｰ名称 "
    xSql = xSql & "  , -1 AS 最終集信POS種別 "
    xSql = xSql & "  , '' AS 最終集信ﾌｫｰﾏｯﾄ名称 "
    xSql = xSql & "  , '' AS 最終集信日時 "
    xSql = xSql & "  , '' AS 集信終了日 "
    xSql = xSql & "  , 0 AS 行番号  "
    xSql = xSql & "  , 0 AS 集信履歴対応ﾌﾗｸﾞ  "
    xSql = xSql & "  , 0 AS 売上日判断基準日時 " 
    xSql = xSql & "  , 0 AS ﾏｽﾀ_売上ﾁｹｯﾄ "
    xSql = xSql & "  , 0 AS ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
    xSql = xSql & "  , 0 AS 日報単品値割引ﾌﾗｸﾞ "
    xSql = xSql & "FROM ( " & vstrSql & ") AS TBL_GROUP "  
    xSql = xSql & "GROUP BY "
    xSql = xSql & "  SESSIONID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 企業名称 "
    xSql = xSql & "  , ｽﾃｰﾀｽ "
    xSql = xSql & "  , ﾒｰｶｰCD "
    xSql = xSql & "  , ﾒｰｶｰ名称 "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , ﾌｫｰﾏｯﾄ名称 "

    afCreateSqlKigyoOnly = xSql

End Function

Function afCreateSqlWhere(byVal vstrTableName, byRef rParameterList)
'************************************************************************
'*  関数名      : afCreateSqlWhere
'*  機能概要    : WHERE句の作成
'*  引数        : byVal：vstrTableName ：WHERE句がかかるテーブル部分の別名
'*                byRef：rParameterList：パラメタリスト
'*  戻り値      : WHERE句:正常時、"":異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    afCreateSqlWhere = ""

    Dim xSql
    Dim xIdx
    Dim xArray

    '～～必須条件～～
    '店舗自体が終わってないことの確認
    xSql = xSql & " WHERE "
	xSql = xSql & " CASE WHEN " & vstrTableName & ".ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
	xSql = xSql & "           THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間," & vstrTableName & ".ASPITﾃﾞｰﾀ終了日付),111) "
	xSql = xSql & "           ELSE '9999/99/99' "
	xSql = xSql & "      END > ? "
    Call rParameterList.AddVarchar(Left(cfSetDateTime(), 10), 10)      'ASPITﾃﾞｰﾀ終了日付, varchar(10)

    '～～画面入力によるWHERE句～～
    '企業CD
    If aplngKigyoCd > 0 Then
        xSql = xSql & " AND " & vstrTableName & ".企業CD = ? "
        Call rParameterList.AddNumeric(aplngKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
    End If

    '検索時の検索項目（設定値OR最終集信情報）
    Dim xstrSearchMaker
    Dim xstrSearchFormat
    If aplngSearch = P_CON_SERCH_CONFIG Then
        xstrSearchMaker  = "ﾒｰｶｰCD"
        xstrSearchFormat = "POS種別"
    Else 
        xstrSearchMaker  = "最終集信ﾒｰｶｰCD"
        xstrSearchFormat = "最終集信POS種別"
    End If

    'メーカー
    If Trim(apstrMakerMulti) = "0" Then
        '「0」は指定なしなので条件不要
    ElseIf apstrMakerMulti <> "" Then
        xArray = Split(apstrMakerMulti, ",")
        xSql = xSql & " AND " & vstrTableName & "." & xstrSearchMaker & " IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call rParameterList.AddNumeric(Trim(xArray(xIdx)), 2, 0)        'ﾒｰｶｰCD, numeric(2, 0)
        Next
        xSql = xSql & ")"
    End If

    'フォーマット
    If Trim(apstrFormatMulti) = "-1" Then
        '「-1」は指定なしなので条件不要
    ElseIf apstrFormatMulti <> "" Then
        xArray = Split(apstrFormatMulti, ",")
        xSql = xSql & " AND " & vstrTableName & "." & xstrSearchFormat & " IN ("
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSql = xSql & ", ?"
            Else
                xSql = xSql & "?"
            End If
            Call rParameterList.AddNumeric(Trim(xArray(xIdx)), 2, 0)        'POS種別, numeric(2, 0)
        Next
        xSql = xSql & ")"
    End If
    
    '経路
    If aplngKeiroCd <> 0 Then
        xSql = xSql & " AND " & vstrTableName & ".経路CD = ? "
        Call rParameterList.AddNumeric(aplngKeiroCd, 3, 0)                  '経路CD, numeric(3, 0)
    End If

    '最終集信日時
    If apdateLastShushinDay <> "" Then
        '入力の日付が「YYYY/MM/DD」形式、一方DB値は「 HH:MI:SS」まである考慮をする
        If aplngBeforeAfter = P_CON_SHUSHIN_BEFORE Then
            xSql = xSql & " AND " & vstrTableName & ".最終集信日時 < ? "
            Call rParameterList.AddVarchar(cfFormatDateTime(DateAdd("d",  1, apdateLastShushinDay)), 19)   '最終集信日, varchar(19)
            xSql = xSql & " AND " & vstrTableName & ".最終集信日時 <> '' "
        Else 
            xSql = xSql & " AND " & vstrTableName & ".最終集信日時 > ? "
            Call rParameterList.AddVarchar(cfFormatDateTime(DateAdd("d", 0, apdateLastShushinDay)), 19)   '最終集信日, varchar(19)
        End If

    End If

    '設定有無
    If aplngConfig <> P_CON_CONDITION_ALL Then
        If aplngConfig = P_CON_CONDITION_CONFIGURED Then
            '「設定済み」は通常の設定済みと、全店準拠の設定済み
            xSql = xSql & " AND " & vstrTableName & ".ｽﾃｰﾀｽ IN (?, ?) "
            Call rParameterList.AddNumeric(P_CON_STATUS_CONFIGURED, 1, 0)        'ｽﾃｰﾀｽ, numeric(1, 0)
            Call rParameterList.AddNumeric(P_CON_STATUS_FOLLOW_ZENTEN, 1, 0)     'ｽﾃｰﾀｽ, numeric(1, 0)
        ElseIf aplngConfig = P_CON_CONDITION_RESERVATION Then
            '「保留」は通常の保留と、全店準拠の保留
            xSql = xSql & " AND " & vstrTableName & ".ｽﾃｰﾀｽ IN (?, ?) "
            Call rParameterList.AddNumeric(P_CON_STATUS_RESERVATION, 1, 0)        'ｽﾃｰﾀｽ, numeric(1, 0)
            Call rParameterList.AddNumeric(P_CON_STATUS_ZENTEN_RESERVE, 1, 0)     'ｽﾃｰﾀｽ, numeric(1, 0)
        Else
            '未設定
            xSql = xSql & " AND " & vstrTableName & ".ｽﾃｰﾀｽ = ? "
            Call rParameterList.AddNumeric(P_CON_STATUS_NOT_SET, 1, 0)        'ｽﾃｰﾀｽ, numeric(1, 0)
        End If
    End If
    
        
    '集信終了分を含むのチェック
    If aplngConfig = P_CON_CONDITION_CONFIGURED Then
        '集信終了のチェックボックスを見るのは、「設定済み」時のみ
        If aplngConfigCheck = P_CON_FREE_SHUSHINEND Then
            xSql = xSql & " AND (" & vstrTableName & ".集信終了日 = '' OR " & vstrTableName & ".集信終了日 > ?) "
            Call rParameterList.AddVarchar(Mid(apstrWorkCreateDate, 1, 10), 10) '集信終了日, varchar(10)
        End If
    End If

    afCreateSqlWhere = xSql

End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False
    
    Set xParameterList = New ParameterList
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_売上ﾃﾞｰﾀ取込検索] SET"
    xSql = xSql & " [行番号] = 0"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)")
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
    xParameterList.Clear()
    
    
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WM_売上ﾃﾞｰﾀ取込検索] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WM_売上ﾃﾞｰﾀ取込検索].[SESSIONID]"
    xSql = xSql & ",[WM_売上ﾃﾞｰﾀ取込検索].[作成日時]"
    xSql = xSql & ",[WM_売上ﾃﾞｰﾀ取込検索].[サーバー名]"

    xSql = xSql & ",[WM_売上ﾃﾞｰﾀ取込検索].[企業CD]"
    xSql = xSql & ",[WM_売上ﾃﾞｰﾀ取込検索].[店舗CD]"
    xSql = xSql & ",[WM_売上ﾃﾞｰﾀ取込検索].[POS種別]"
    xSql = xSql & ",[WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別]"

    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    Select Case aplngOrder
        Case P_CON_ORDER_RCVPOS_KIGYO_TENPO
            xSql = xSql & "   CASE WHEN [WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別] = -1 THEN 1 ELSE 0 END ASC "
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別] ASC "
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[企業CD] ASC"
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[店舗CD] ASC"
            xSql = xSql & " , CASE WHEN [WM_売上ﾃﾞｰﾀ取込検索].[POS種別] = -1 THEN 1 ELSE 0 END ASC"
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[POS種別] ASC"
        Case P_CON_ORDER_POS_KIGYO_TENPO
            xSql = xSql & "   CASE WHEN [WM_売上ﾃﾞｰﾀ取込検索].[POS種別] = -1 THEN 1 ELSE 0 END ASC"
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[POS種別] ASC"
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[企業CD] ASC"
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[店舗CD] ASC"
            xSql = xSql & " , CASE WHEN [WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別] = -1 THEN 1 ELSE 0 END ASC "
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別] ASC"
        Case P_CON_ORDER_KIGYO_TENPO
            xSql = xSql & "   [WM_売上ﾃﾞｰﾀ取込検索].[企業CD] ASC"
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[店舗CD] ASC"
            xSql = xSql & " , CASE WHEN [WM_売上ﾃﾞｰﾀ取込検索].[POS種別] = -1 THEN 1 ELSE 0 END ASC"
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[POS種別] ASC"
            xSql = xSql & " , CASE WHEN [WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別] = -1 THEN 1 ELSE 0 END ASC "
            xSql = xSql & " , [WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別] ASC"
    End Select
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WM_売上ﾃﾞｰﾀ取込検索] WITH(NOLOCK) "
    xSql = xSql & " WHERE [WM_売上ﾃﾞｰﾀ取込検索].[SESSIONID] = ?"
    xSql = xSql & " AND [WM_売上ﾃﾞｰﾀ取込検索].[作成日時] = ?"
    xSql = xSql & " AND [WM_売上ﾃﾞｰﾀ取込検索].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID]     = [WM_売上ﾃﾞｰﾀ取込検索].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時]        = [WM_売上ﾃﾞｰﾀ取込検索].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名]      = [WM_売上ﾃﾞｰﾀ取込検索].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD]          = [WM_売上ﾃﾞｰﾀ取込検索].[企業CD]"
    xSql = xSql & " AND TMP.[店舗CD]          = [WM_売上ﾃﾞｰﾀ取込検索].[店舗CD]"
    xSql = xSql & " AND TMP.[POS種別]         = [WM_売上ﾃﾞｰﾀ取込検索].[POS種別]"
    xSql = xSql & " AND TMP.[最終集信POS種別] = [WM_売上ﾃﾞｰﾀ取込検索].[最終集信POS種別]"
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumber = True
    Case Else
        afUpdateWork_RowNumber = False
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTemp
    Dim xTempCnt
    Dim xTempTbl()
    Dim xIdx
    
    afGetWorkDataList = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WM_売上ﾃﾞｰﾀ取込検索] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] > 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [企業CD]"          '0
    xSql = xSql & ",[店舗CD]"          '1
    xSql = xSql & ",[POS種別]"         '2
    xSql = xSql & ",[ﾒｰｶｰCD]"          '3
    xSql = xSql & ",CASE WHEN 店舗CD = 0 OR ｽﾃｰﾀｽ = 0 "
    xSql = xSql & "           OR (経路PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND 経路通信種類 = " & P_CON_TSUSHIN_FTP & " AND 経路設定単位 = " & P_CON_CONFIG_BY_TENPO & ") THEN '' "
    xSql = xSql & "      ELSE '複写' "
    xSql = xSql & " END AS 複写有無 "   '4
    xSql = xSql & ",[企業名称]"         '5
    xSql = xSql & ",[店舗名称]"         '6
    xSql = xSql & ",[ｽﾃｰﾀｽ] "           '7
    xSql = xSql & ",[ﾒｰｶｰ名称]"         '8
    xSql = xSql & ",[ﾌｫｰﾏｯﾄ名称]"       '9
    xSql = xSql & ",[POS機種名]"        '10
    xSql = xSql & ",[経路名称]"         '11
    xSql = xSql & ",[売上実績_時間別]"        '12
    xSql = xSql & ",[売上実績_ﾒﾆｭｰ別]"        '13
    xSql = xSql & ",[売上実績_時間別ﾒﾆｭｰ]"    '14
    xSql = xSql & ",[売上実績_客層別]"        '15
    xSql = xSql & ",[売上実績_時間別客層]"    '16
    xSql = xSql & ",[売上実績_支払明細]"      '17
    xSql = xSql & ",[売上実績_値引明細]"      '18
    xSql = xSql & ",[売上実績_ﾁｹｯﾄ売上]"      '19
    xSql = xSql & ",[売上実績_ｸﾚｼﾞｯﾄ売上]"    '20
    xSql = xSql & ",[売上実績_ﾃｲｸｱｳﾄ売上]"    '21
    xSql = xSql & ",[売上実績_取消明細]"      '22
    xSql = xSql & ",[売上実績_売上速報]"      '23
    xSql = xSql & ",[ﾏｽﾀ_店舗ﾒﾆｭｰ]"           '24
    xSql = xSql & ",[ﾏｽﾀ_店舗ﾒﾆｭｰ部門]"       '25
    xSql = xSql & ",[ﾏｽﾀ_客層]"               '26
    xSql = xSql & ",[ﾏｽﾀ_売上区分]"           '27
    xSql = xSql & ",[ﾏｽﾀ_値引区分]"           '28
    xSql = xSql & ",[ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社]"         '29
    xSql = xSql & ",[ﾏｽﾀ_売上ﾁｹｯﾄ]"           '30
    xSql = xSql & ",[ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ]"         '31
    xSql = xSql & ",[最終集信ﾒｰｶｰ名称]"       '32
    xSql = xSql & ",[最終集信ﾌｫｰﾏｯﾄ名称]"     '33
    xSql = xSql & ",[最終集信日時]"           '34
    xSql = xSql & ",CASE WHEN [最終集信日時] <> '' THEN '表示' "
    xSql = xSql & "      ELSE '' "             
    xSql = xSql & " END AS 集信履歴表示 "     '35
    xSql = xSql & ",[集信終了日]"             '36
    xSql = xSql & ",[集信履歴対応ﾌﾗｸﾞ] "      '37
    xSql = xSql & ",[経路CD]"                 '38 '登録画面へ渡す引数用

    xSql = xSql & " FROM [WM_売上ﾃﾞｰﾀ取込検索] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 4, 0)    '行番号, numeric(4, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 4, 0)      '行番号, numeric(4, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function


Function afGetSearchConditions()
'************************************************************************
'*  関数名      : afGetSearchConditions()
'*  機能概要    : 検索条件につかう情報の取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xArray
    Dim xlngTenpoIndex
    Dim xstrTenpoNameSolo
    Dim xstrMakerNameSolo
    Dim xstrFormatNameSolo

    '企業
    If aplngKigyoCd <> 0 Then
        If Not (afGetSelectedKigyo()) Then
            Exit Function
        End If
    End If

    '店舗（複数選択、２件以上ある場合は「＊＊＊、他＊件」と表示）
    apstrTenpoMultiName = ""
    If apstrTenpoMulti <> "" Then
        xArray = Split(apstrTenpoMulti, ",")

        For xIdx = 0 To UBound(xArray)
            xlngTenpoIndex = cLng(Trim(xArray(xIdx)))
            xstrTenpoNameSolo = ""
            aplngTenpoCd = xlngTenpoIndex
            If Not (afGetSelectedTenpo()) Then
                Exit Function
            End If
            If apSelectedTenpo.RecordCnt > 0 Then
                xstrTenpoNameSolo = apSelectedTenpo.RecordTbl(P_CON_IDX_TENPO_TENPONAME, 0)
            ElseIf xlngTenpoIndex = -1 And aplngTenpoCd = 0 Then
                xstrTenpoNameSolo = ""
            ElseIf xlngTenpoIndex = 0 And aplngTenpoCd = 0 Then
                xstrTenpoNameSolo = P_CON_ZENTEN_NAME
            End If
            If xstrTenpoNameSolo <> "" Then
                If apstrTenpoMultiName = "" Then
                    apstrTenpoMultiName = apstrTenpoMultiName & xstrTenpoNameSolo
                End If
            End If
        Next
        If UBound(xArray) <> 0 Then
            apstrTenpoMultiName = apstrTenpoMultiName & "、他" & UBound(xArray) & "件"
        End If
    End If


    'メーカー（複数選択、２件以上ある場合は「＊＊＊、他＊件」と表示）
    apstrMakerMultiName = ""
    If apstrMakerMulti <> "" Then
        xArray = Split(apstrMakerMulti, ",")

        For xIdx = 0 To UBound(xArray)
            aplngMakerCd = Trim(xArray(xIdx))
            xstrMakerNameSolo = ""
            If Not (afGetSelectedMaker()) Then
                Exit Function
            End If

            If apSelectedMaker.RecordCnt > 0 Then
                xstrMakerNameSolo = apSelectedMaker.RecordTbl(P_CON_IDX_MAKER_MAKERNAME, 0)
            ElseIf aplngMakerCd = "0" Then
                xstrMakerNameSolo = ""
            End If
            If xstrMakerNameSolo <> "" Then
                If apstrMakerMultiName = "" Then
                    apstrMakerMultiName = apstrMakerMultiName & xstrMakerNameSolo
                End If
            End If
        Next
        If UBound(xArray) <> 0 Then
            apstrMakerMultiName = apstrMakerMultiName & "、他" & UBound(xArray) & "件"
        End If
    End If

    'フォーマット（複数選択、２件以上ある場合は「＊＊＊、他＊件」と表示）
    apstrFormatMultiName = ""
    If apstrFormatMulti <> "" Then
        xArray = Split(apstrFormatMulti, ",")

        For xIdx = 0 To UBound(xArray)
            aplngPosType = Trim(xArray(xIdx))
            xstrFormatNameSolo = ""
            If Not (afGetSelectedFormat()) Then
                Exit Function
            End If
            If apSelectedFormat.RecordCnt > 0 Then
                xstrFormatNameSolo = apSelectedFormat.RecordTbl(P_CON_IDX_FORMAT_FORMATNAME, 0)
            ElseIf aplngPosType = "-1" Then
                xstrFormatNameSolo = ""
            End If
            If xstrFormatNameSolo <> "" Then
                If apstrFormatMultiName = "" Then
                    apstrFormatMultiName = apstrFormatMultiName & xstrFormatNameSolo
                End If
            End If
        Next
        If UBound(xArray) <> 0 Then
            apstrFormatMultiName = apstrFormatMultiName & "、他" & UBound(xArray) & "件"
        End If
    End If

    '経路
    If aplngKeiroCd <> 0 Then
        If Not (afGetSelectedKeiro_KeiroOnly()) Then
            Exit Function
        End If
    End If

End Function



Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考            : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Dim xKigyoName   
    Dim xTenpoName   
    Dim xMakerName   
    Dim xFormatName  
    Dim xKeiroName   
    Dim xLastRcvTime
    Dim xConfigOnOff
    Dim xOrderBy

    xKigyoName   = ""
    xTenpoName   = ""
    xMakerName   = ""
    xFormatName  = ""
    xKeiroName   = ""
    xLastRcvTime = ""
    xConfigOnOff = ""
    xOrderBy     = ""
    
    '企業
    If Not IsEmpty(apSelectedKigyo) Then
        xKigyoName = apSelectedKigyo.RecordTbl(P_CON_IDX_KIGYO_KIGYONAME, 0)
    End If

    '店舗
    xTenpoName  = apstrTenpoMultiName
    'メーカー
    xMakerName  = apstrMakerMultiName
    'フォーマット
    xFormatName = apstrFormatMultiName

    '経路
    If Not IsEmpty(apSelectedKeiro) Then
        xKeiroName = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIRONAME, 0)
    End If

    '最終集信日時
    If apdateLastShushinDay <> "" Then
        xLastRcvTime = Year(cDate(apdateLastShushinDay)) & "年" & _
                       Month(cDate(apdateLastShushinDay)) & "月" & _
                       Day(cDate(apdateLastShushinDay)) & "日"
        If aplngBeforeAfter = P_CON_SHUSHIN_BEFORE Then
            xLastRcvTime = xLastRcvTime & "以前"
        Else
            xLastRcvTime = xLastRcvTime & "以後"
        End If
    End If

    '設定有無
    xConfigOnOff = aparrStatusName_Condition(aplngConfig)
    If aplngConfigCheck = 1 Then
        '集信終了分を含む場合
        xConfigOnOff = xConfigOnOff & "（集信終了分を含む）"
    End If

    '表示順
    If aplngOrder = P_CON_ORDER_KIGYO_TENPO Then
        xOrderBy = "企業／店舗"
    ElseIf aplngOrder = P_CON_ORDER_POS_KIGYO_TENPO Then
        xOrderBy = "設定フォーマット／企業／店舗"
    Else 
        xOrderBy = "最終集信フォーマット／企業／店舗"
    End If

    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div class="clearfix">
    <div class="divKensakuJyoken left" style="margin-top : 5px; margin-bottom : 5px;">
        <table>
        <tr>
            <td width="150px">企業名</td>
            <td>：</td>
            <td width="300px"><% cwStr(xKigyoName) %></td>
            <td width="150px">店舗名</td>
            <td>：</td>
            <td width="300px"><% cwStr(xTenpoName) %></td>
        </tr>
        <tr>
            <td width="150px">売上連携メーカー</td>
            <td>：</td>
            <td width="300px"><% cwStr(xMakerName) %></td>
            <td width="150px">フォーマット</td>
            <td>：</td>
            <td width="300px"><% cwStr(xFormatName) %></td>
        </tr>
        <tr>
            <td width="150px">集信経路</td>
            <td>：</td>
            <td width="300px"><% cwStr(xKeiroName) %></td>
            <td width="150px">最終集信日時</td>
            <td>：</td>
            <td width="300px"><% cwStr(xLastRcvTime) %></td>
        </tr>
        <tr>
            <td width="150px">設定有無</td>
            <td>：</td>
            <td width="300px"><% cwStr(xConfigOnOff) %></td>
            <td width="150px">表示順</td>
            <td>：</td>
            <td width="300px"><% cwStr(xOrderBy) %></td>
        </tr>
        </table>
    </div>
</div>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub


Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'************************************************************************
    Dim xMaxPage            '総ページ数
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < xMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons">
<tr>
    <td width="90px">
    </td>
    <td width="90px">
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right">
        <select id="lngCurrentPage" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To xMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(xMaxPage) %>ページ
    </td>
    <td width="60px" class="cell_left">
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="140px" class="cell_right" style="padding-right: 10px">
        表示件数
        <select id="lngMeisaiDisplayCount" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<table class="tbl_radius tbl_shadow tbl_border">
<%
Call asCreateHtml_MeisaiSearch_TableHeader()
If apMeisaiDBResult.RecordCnt > 0 Then
    Dim xstrPreKigyoName
    xstrPreKigyoName = ""
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        Call asCreateHtml_MeisaiSearch_TableField(xIdx, xstrPreKigyoName)
    Next
End If
%>
</table>
<input type="hidden" id="hidYouto" value="<% cwStr(aplngYouto) %>" />
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
<% 
    Dim xlngRowSpan
    Dim xlngWidth
    If aplngYouto = P_CON_YOUTO_ALL Then
        xlngRowSpan = 2
        xlngWidth   = 60
    Else
        xlngRowSpan = 1
        xlngWidth   = 120
    End If
%>

<tr>

<% If aplngYouto = P_CON_YOUTO_ALL Then %>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:40px" nowrap>複写元<br />選択</td>
<% End If %>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:90px" nowrap>企業名</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:90px" nowrap>店舗名</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:<% cwStr(xlngWidth) %>px" nowrap>設定<br />有無</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:<% cwStr(xlngWidth) %>px" nowrap>設定<br />POS<br />メーカー</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:<% cwStr(xlngWidth) %>px " nowrap>設定フォーマット</td>
<% If aplngYouto = P_CON_YOUTO_ALL Then %>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:40px" nowrap>設定<br />POS<br />機種名</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:40px" nowrap>集信経路</td>
    <td class="cell_header cell_center" colspan="12" nowrap>データ種類（売上実績）</td>
    <td class="cell_header cell_center" colspan="8"  nowrap>データ種類（マスタ）</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:60px" nowrap>最終集信<br />POS<br />メーカー</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:70px" nowrap>最終集信<br />フォーマット</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:60px" nowrap>最終集信<br />日時</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:40px" nowrap>集信<br />履歴<br />表示</td>
    <td class="cell_header cell_center" rowspan="<% cwStr(xlngRowSpan) %>" style="width:40px" nowrap>集信<br />終了日</td>
<% End If %>
</tr>
<% If aplngYouto = P_CON_YOUTO_ALL Then %>
<tr>
    <td class="cell_header cell_center" style="width:30px" nowrap>時間</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>ﾒﾆｭｰ</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>時間<br />ﾒﾆｭｰ</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>客層</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>時間<br />客層</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>支払<br />明細</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>値引<br />明細</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>ﾁｹｯﾄ</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>ｸﾚ<br />ｼﾞｯﾄ</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>ﾃｲｸ<br />ｱｳﾄ</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>取消<br />明細</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>速報</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>店舗<br />ﾒﾆｭｰ</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>店舗<br />ﾒﾆｭｰ<br />部門</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>客層</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>売上<br />区分</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>値引<br />区分</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>ｸﾚ<br />ｼﾞｯﾄ<br />会社</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>売上<br />ﾁｹｯﾄ</td>
    <td class="cell_header cell_center" style="width:30px" nowrap>ﾒﾆｭ-<br />ｸﾞﾙ<br />ｰﾌﾟ</td>
</tr>
<% End If %>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx, byRef rstrPreKigyoName)
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx            : インデックス
'*              : ByRef vstrPreKigyoName: 前行に印字した企業名（１行目では""で渡す）
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Const IDX_KIGYOCD                 = 0
    Const IDX_TENPOCD                 = 1
    Const IDX_POSTYPE                 = 2
    Const IDX_MAKERCD                 = 3
    Const IDX_COPY_LINK               = 4
    Const IDX_KIGYONAME               = 5
    Const IDX_TENPONAME               = 6
    Const IDX_CONFIG_ONOFF            = 7
    Const IDX_CONFIG_MAKER            = 8
    Const IDX_CONFIG_FORMAT           = 9
    Const IDX_CONFIG_POSNAME          = 10
    Const IDX_CONFIG_KEIRO            = 11
    Const IDX_JISSEKI_JIKAN           = 12
    Const IDX_JISSEKI_MENU            = 13
    Const IDX_JISSEKI_JIKANMENU       = 14
    Const IDX_JISSEKI_KYAKUSO         = 15
    Const IDX_JISSEKI_JIKANKYAKUSO    = 16
    Const IDX_JISSEKI_PAY_MEISAI      = 17
    Const IDX_JISSEKI_DISCOUNT_MEISAI = 18
    Const IDX_JISSEKI_TICKET          = 19
    Const IDX_JISSEKI_CREDIT          = 20
    Const IDX_JISSEKI_TAKEOUT         = 21
    Const IDX_JISSEKI_TORIKESHI       = 22
    Const IDX_JISSEKI_SOKUHOU         = 23
    Const IDX_MASTER_MENU             = 24
    Const IDX_MASTER_MENUBUMON        = 25
    Const IDX_MASTER_KYAKUSO          = 26
    Const IDX_MASTER_PAY              = 27
    Const IDX_MASTER_DISCOUNT         = 28
    Const IDX_MASTER_CREDIT           = 29
    Const IDX_MASTER_URIAGETICKET     = 30
    Const IDX_MASTER_MENUGROUP        = 31
    Const IDX_RECEIVE_MAKER           = 32
    Const IDX_RECEIVE_FORMAT          = 33
    Const IDX_RECEIVE_LASTTIME        = 34
    Const IDX_RECEIVE_LOG             = 35
    Const IDX_ENDDAY                  = 36
    Const IDX_RIREKI_TAIOU_FLAG       = 37
    Const IDX_CONFIG_KEIROCD          = 38 '経路CD（引数用）
%>
<tr>
<% If aplngYouto = P_CON_YOUTO_ALL Then %>
    <% '複写リンク' %>
    <td class="cell_field cell_center" nowrap>
        <a href='#' onclick="asOpenPopupCopyAtOneTimeLayer_Init(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYOCD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPOCD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_POSTYPE, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MAKERCD, vIdx)) %>);">
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_COPY_LINK, vIdx)) %>
        </a>
    </td>
<% End If %>

    <% '企業名' %>
    <td class="cell_field cell_left" nowrap>
        <% If rstrPreKigyoName = cStr(apMeisaiDBResult.RecordTbl(IDX_KIGYONAME, vIdx)) Then %>
        <% Else %>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYONAME, vIdx)) %>
        <% End If
        '企業名の退避
        rstrPreKigyoName = cStr(apMeisaiDBResult.RecordTbl(IDX_KIGYONAME, vIdx))
        %>
    </td>

    <% '店舗名' %>
    <td class="cell_field cell_left" nowrap>
        <% If cLng(apMeisaiDBResult.RecordTbl(IDX_CONFIG_ONOFF, vIdx)) = P_CON_STATUS_NOT_SET Or aplngYouto = P_CON_YOUTO_KIGYO Then %>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPONAME, vIdx)) %>
        <% Else %>        
            <a href='#' onclick="asLoadTargetData(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYOCD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPOCD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_POSTYPE, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_CONFIG_KEIROCD, vIdx)) %>);">
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPONAME, vIdx)) %>
            </a>
        <% End If %>
    </td>

    <% '設定有無' %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(aparrStatusName(apMeisaiDBResult.RecordTbl(IDX_CONFIG_ONOFF, vIdx))) %>
    </td>

    <% '設定POSメーカー' %>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_CONFIG_MAKER, vIdx)) %>
    </td>

    <% '設定POSフォーマット' %>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_CONFIG_FORMAT, vIdx)) %>
    </td>

<% If aplngYouto = P_CON_YOUTO_ALL Then %>
    <% '設定POS機種名' %>
    <% If cLng(apMeisaiDBResult.RecordTbl(IDX_TENPOCD, vIdx)) = 0 Then %>
        <td class="cell_field_gray cell_left" nowrap>
        </td>
    <% Else %>
        <td class="cell_field cell_left" nowrap>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_CONFIG_POSNAME, vIdx)) %>
        </td>
    <% End If %>
    <% '設定POS集信経路' %>
    <td class="cell_field cell_left" nowrap>
        <% If cLng(apMeisaiDBResult.RecordTbl(IDX_CONFIG_ONOFF, vIdx)) = P_CON_STATUS_FOLLOW_ZENTEN Or cLng(apMeisaiDBResult.RecordTbl(IDX_CONFIG_ONOFF, vIdx)) = P_CON_STATUS_ZENTEN_RESERVE Then %>
            <% cwStr(aparrStatusName(P_CON_STATUS_FOLLOW_ZENTEN)) %>
        <% Else %>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_CONFIG_KEIRO, vIdx)) %>
        <% End If %>
    </td>

    <% If cLng(apMeisaiDBResult.RecordTbl(IDX_CONFIG_ONOFF, vIdx)) = P_CON_STATUS_FOLLOW_ZENTEN Or cLng(apMeisaiDBResult.RecordTbl(IDX_CONFIG_ONOFF, vIdx)) = P_CON_STATUS_ZENTEN_RESERVE Then %>
        <% '全店準拠の場合、colspan' %>
        <% '売上実績：時間別' %>
        <td colspan="12" class="cell_field cell_center" nowrap>
            全店設定に準拠
        </td>
        <td colspan="8" class="cell_field cell_center" nowrap>
            全店設定に準拠
        </td>
    <% ElseIf cLng(apMeisaiDBResult.RecordTbl(IDX_CONFIG_ONOFF, vIdx)) = P_CON_STATUS_NOT_SET Then %>
        <% '未設定の場合、表示なし' %>
        <% '売上実績：時間別' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：メニュー別' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：時間別メニュー' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：客層別' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：時間別客層' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：支払明細' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：値引明細' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：チケット売上' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：クレジット売上' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：テイクアウト売上' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：取消明細' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% '売上実績：売上速報' %>
        <td class="cell_field cell_center" nowrap>
        </td>

        <% 'マスタ：店舗ﾒﾆｭｰ' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% 'マスタ：店舗ﾒﾆｭｰ部門' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% 'マスタ：客層' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% 'マスタ：売上区分' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% 'マスタ：値引区分' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% 'マスタ：ｸﾚｼﾞｯﾄ会社' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% 'マスタ：売上ﾁｹｯﾄ' %>
        <td class="cell_field cell_center" nowrap>
        </td>
        <% 'マスタ：ﾒﾆｭｰｸﾞﾙｰﾌﾟ' %>
        <td class="cell_field cell_center" nowrap>
        </td>
    <% Else %>
        <% '全店準拠と未設定でない場合、それぞれ表示' %>
        <% '売上実績：時間別' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_JIKAN, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_JIKAN, vIdx))) %>
        </td>
        <% '売上実績：メニュー別' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_MENU, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_MENU, vIdx))) %>
        </td>
        <% '売上実績：時間別メニュー' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_JIKANMENU, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_JIKANMENU, vIdx))) %>
        </td>
        <% '売上実績：客層別' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_KYAKUSO, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_KYAKUSO, vIdx))) %>
        </td>
        <% '売上実績：時間別客層' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_JIKANKYAKUSO, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_JIKANKYAKUSO, vIdx))) %>
        </td>
        <% '売上実績：支払明細' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_PAY_MEISAI, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_PAY_MEISAI, vIdx))) %>
        </td>
        <% '売上実績：値引明細' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_DISCOUNT_MEISAI, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_DISCOUNT_MEISAI, vIdx))) %>
        </td>
        <% '売上実績：チケット売上' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_TICKET, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_TICKET, vIdx))) %>
        </td>
        <% '売上実績：クレジット売上' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_CREDIT, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_CREDIT, vIdx))) %>
        </td>
        <% '売上実績：テイクアウト売上' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_TAKEOUT, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_TAKEOUT, vIdx))) %>
        </td>
        <% '売上実績：取消明細' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_TORIKESHI, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_TORIKESHI, vIdx))) %>
        </td>
        <% '売上実績：売上速報' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_SOKUHOU, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_JISSEKI_SOKUHOU, vIdx))) %>
        </td>

        <% 'マスタ：店舗ﾒﾆｭｰ' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_MENU, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_MENU, vIdx))) %>
        </td>
        <% 'マスタ：店舗ﾒﾆｭｰ部門' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_MENUBUMON, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_MENUBUMON, vIdx))) %>
        </td>
        <% 'マスタ：客層' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_KYAKUSO, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_KYAKUSO, vIdx))) %>
        </td>
        <% 'マスタ：売上区分' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_PAY, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_PAY, vIdx))) %>
        </td>
        <% 'マスタ：値引区分' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_DISCOUNT, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_DISCOUNT, vIdx))) %>
        </td>
        <% 'マスタ：ｸﾚｼﾞｯﾄ会社' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_CREDIT, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_CREDIT, vIdx))) %>
        </td>
        <% 'マスタ：売上ﾁｹｯﾄ' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_URIAGETICKET, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_URIAGETICKET, vIdx))) %>
        </td>
        <% 'マスタ：ﾒﾆｭｰｸﾞﾙｰﾌﾟ' %>
        <td class="cell_field<% If cLng(apMeisaiDBResult.RecordTbl(IDX_MASTER_MENUGROUP, vIdx)) = P_CON_KUBUN_NOT_COVERED Then %>_gray<% End If %> cell_center" nowrap>
            <% cwStr(aparrKubunName(apMeisaiDBResult.RecordTbl(IDX_MASTER_MENUGROUP, vIdx))) %>
        </td>


    <% End If %>

    <% If cLng(apMeisaiDBResult.RecordTbl(IDX_TENPOCD, vIdx)) = 0 Then %>
        <% '集信POSメーカー' %>
        <td class="cell_field_gray cell_left" nowrap>
        </td>
        <% '集信POSフォーマット' %>
        <td class="cell_field_gray cell_left" nowrap>
        </td>
        <% '最終集信日時' %>
        <td class="cell_field_gray cell_center" nowrap>
        </td>
        <% '集信ログリンク' %>
        <td class="cell_field_gray cell_center" nowrap>
        </td>
    <% Else %>
        <%
        Dim xstrFieldClassRireki
        If cLng(apMeisaiDBResult.RecordTbl(IDX_RIREKI_TAIOU_FLAG, vIdx)) = 0 Then 
            xstrFieldClassRireki = "cell_field_gray"
        Else
            xstrFieldClassRireki = "cell_field"
        End If
        %>
        <% '集信POSメーカー' %>
        <td class="<% cwStr(xstrFieldClassRireki) %> cell_left" nowrap>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_RECEIVE_MAKER, vIdx)) %>
        </td>
        <% '集信POSフォーマット' %>
        <td class="<% cwStr(xstrFieldClassRireki) %> cell_left" nowrap>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_RECEIVE_FORMAT, vIdx)) %>
        </td>
        <% '最終集信日時' %>
        <td class="<% cwStr(xstrFieldClassRireki) %> cell_center" nowrap>
            <% cwStr(apMeisaiDBResult.RecordTbl(IDX_RECEIVE_LASTTIME, vIdx)) %>
        </td>
        <% '集信ログリンク' %>
        <td class="<% cwStr(xstrFieldClassRireki) %> cell_center" nowrap>
            <a href='#' onclick="asCallReceiveHistoryLayerFromList(<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KIGYOCD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPOCD, vIdx)) %>, <% cwStr(apMeisaiDBResult.RecordTbl(IDX_POSTYPE, vIdx)) %>);">
                <% cwStr(apMeisaiDBResult.RecordTbl(IDX_RECEIVE_LOG, vIdx)) %>
            </a>
        </td>
    <% End If %>

    <% '集信終了日' %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_ENDDAY, vIdx)) %>
    </td>

<% End If %>
</tr>

<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>

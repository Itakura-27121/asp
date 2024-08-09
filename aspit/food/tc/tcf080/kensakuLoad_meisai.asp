<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim aplngReferChorikouteiKubun   '参照元区分（1:半製品 2:業態メニュー 3:店舗メニュー）※店舗ログイン時の参照元も含めて判断
    Dim apblnSearchRecipeShokuzaiCodeFlg    'レシピ食材コード検索ﾌﾗｸﾞ
    Dim apblnSearchRecipeShokuzaiNameFlg    'レシピ食材名称検索ﾌﾗｸﾞ
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate                         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    aplngCurrentPage                            = apRequestDataMap.GetLng("lngCurrentPage", 1)
    aplngDisplayCount                           = apRequestDataMap.GetLng("lngDisplayCount", 0)
    apstrSourceId                               = apRequestDataMap.GetStr("strSourceId")
    apstrKitenDay                               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngKouteihyoSearchTarget                  = apRequestDataMap.GetLng("lngKouteihyoSearchTarget", P_CON_KOUTEIHYO_SEARCH_TARGET_ALL)
    aplngNotCreated_TemporarySaveKubun          = apRequestDataMap.GetLng("lngNotCreated_TemporarySaveKubun", P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP)
    apblnCreatedStatus_ExistTemp                = apRequestDataMap.GetBool("blnCreatedStatus_ExistTemp")
    apblnCreatedStatus_Complete_Open            = apRequestDataMap.GetBool("blnCreatedStatus_Complete_Open")
    apblnCreatedStatus_Complete_NotOpenLatest   = apRequestDataMap.GetBool("blnCreatedStatus_Complete_NotOpenLatest")
    apblnCreatedStatus_Complete_NotOpen         = apRequestDataMap.GetBool("blnCreatedStatus_Complete_NotOpen")
    apblnCreatedStatus_StopOpening              = apRequestDataMap.GetBool("blnCreatedStatus_StopOpening")
    aplngKouteihyoLayoutCode                    = apRequestDataMap.GetLng("lngKouteihyoLayoutCode", 0)
    apdateLatestUpdateDateFrom                  = apRequestDataMap.GetStr("dateLatestUpdateDateFrom")
    apdateLatestUpdateDateTo                    = apRequestDataMap.GetStr("dateLatestUpdateDateTo")
    aplngChouriKouteiKubun                      = apRequestDataMap.GetLng("lngChouriKouteiKubun", P_CON_CHOURI_KBN_HANSEIHIN)
    apstrSelGyotai                              = apRequestDataMap.GetStr("arrMultiGyotai")
    apstrSelTenpo                               = apRequestDataMap.GetStr("arrMultiTenpo")
    apstrSelMenuGroup                           = apRequestDataMap.GetStr("strMenuGroup")
    apstrSelMenuBumon                           = apRequestDataMap.GetStr("strMenuBumon")
    apstrSelMenuBunrui1                         = apRequestDataMap.GetStr("strMenuBunrui1")
    apstrSelMenuBunrui2                         = apRequestDataMap.GetStr("strMenuBunrui2")
    apstrSelDaiChuBunrui                        = apRequestDataMap.GetStr("arrMultiDaiChuBunrui")
    aplngMenuCodeShiteiMethod                   = apRequestDataMap.GetLng("lngMenuCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrMenuCodeFrom                           = apRequestDataMap.GetStr("strMenuCodeFrom")
    apstrMenuCodeTo                             = apRequestDataMap.GetStr("strMenuCodeTo")
    apstrMenuCode                               = apRequestDataMap.GetStr("strMenuCode")
    apstrMenuName                               = apRequestDataMap.GetStr("strMenuName")
    aplngHanseihinCodeShiteiMethod              = apRequestDataMap.GetLng("lngHanseihinCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrHanseihinCodeFrom                      = apRequestDataMap.GetStr("strHanseihinCodeFrom")
    apstrHanseihinCodeTo                        = apRequestDataMap.GetStr("strHanseihinCodeTo")
    apstrHanseihinCode                          = apRequestDataMap.GetStr("strHanseihinCode")
    apstrHanseihinName                          = apRequestDataMap.GetStr("strHanseihinName")
    apdateKijunDate                             = apRequestDataMap.GetStr("dateKijunDate")
    apblnNowUsing                               = apRequestDataMap.GetBool("blnNowUsing")
    apblnBeforeUsing                            = apRequestDataMap.GetBool("blnBeforeUsing")
    apblnEndUsing                               = apRequestDataMap.GetBool("blnEndUsing")
    apstrKigyoShokuzaiCode                      = apRequestDataMap.GetStr("strKigyoShokuzaiCd")
    aplngShokuzaiCodeShiteiMethod               = apRequestDataMap.GetLng("lngShokuzaiCodeShiteiMethod", G_CON_SHITEI_METHOD_VALUE)
    apstrShokuzaiCodeFrom                       = apRequestDataMap.GetStr("strShokuzaiCodeFrom")
    apstrShokuzaiCodeTo                         = apRequestDataMap.GetStr("strShokuzaiCodeTo")
    apstrShokuzaiCode                           = apRequestDataMap.GetStr("strShokuzaiCode")
    apstrShokuzaiName                           = apRequestDataMap.GetStr("strShokuzaiName")
    apblnSearchRecipeShokuzaiCodeFlg            = apRequestDataMap.GetBool("blnSearchRecipeShokuzaiCodeFlg")
    apblnSearchRecipeShokuzaiNameFlg            = apRequestDataMap.GetBool("blnSearchRecipeShokuzaiNameFlg")
    apstrSearchKeyWord                          = apRequestDataMap.GetStr("strSearchKeyWord")
    aplngKeyWordSearchMethod                    = apRequestDataMap.GetLng("lngKeyWordSearchMethod", P_CON_KEY_WORD_SEARCH_METHOD_AND)
    '明細部の表示項目制御用
    apblnIsDisplay_CreateStatus                 = apRequestDataMap.GetBool("blnIsDisplay_CreateStatus")        
    apblnIsDisplay_OpenTCF090Buttons            = apRequestDataMap.GetBool("blnIsDisplay_OpenTCF090Buttons")
    apblnIsDisplay_KoukaiStatus                 = apRequestDataMap.GetBool("blnIsDisplay_KoukaiStatus")
    apblnIsDisplay_KoukaiSetteiButtons          = apRequestDataMap.GetBool("blnIsDisplay_KoukaiSetteiButtons")
    apblnIsDisplay_OpenTCR120Button             = apRequestDataMap.GetBool("blnIsDisplay_OpenTCR120Button")
    apblnIsDisplay_OpenTCF100Button             = apRequestDataMap.GetBool("blnIsDisplay_OpenTCF100Button")
    apblnIsDisplay_UpdateDatetime               = apRequestDataMap.GetBool("blnIsDisplay_UpdateDatetime")
    apblnIsDisplay_LatestKoukaiDatetime         = apRequestDataMap.GetBool("blnIsDisplay_LatestKoukaiDatetime")
    apblnIsDisplay_MenuNewOldKubun              = apRequestDataMap.GetBool("blnIsDisplay_MenuNewOldKubun")
    apblnIsDisplay_StartDate                	= apRequestDataMap.GetBool("blnIsDisplay_StartDate")
    apblnIsDisplay_SelectedLayout               = apRequestDataMap.GetBool("blnIsDisplay_SelectedLayout")

    aplngZeihyojiKubun                          = apRequestDataMap.GetLng("lngZeihyojiKubun",G_CON_TAX_HYOJI_KUBUN_EXCLUDE ) '税表示区分

    If apblnIsTenpo Then
        '店舗ログイン時表示項目を設定
        apblnIsDisplay_OpenTCR120Button = True      '工程表出力ボタン
        apblnIsDisplay_OpenTCF100Button = True      '変更履歴表示ボタン
        apblnIsDisplay_LatestKoukaiDatetime = True  '最終公開日時
        apblnIsDisplay_MenuNewOldKubun = True       '新区分
        apblnIsDisplay_StartDate = True             'メニュー/半製品開始日
    End If

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    If apstrSourceId = "" Then
        Call csCollectOperationLog("検索実行")
    End If
    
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
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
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
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xblnRecipeDLLExecuteFlg     'レシピ展開DLL実行フラグ

    '初期値のセット
    xblnRecipeDLLExecuteFlg = False
    
    If apstrSourceId = "" Then
        '--------------------------------------------------------
        ' ワークテーブル内のデータ事前削除
        '--------------------------------------------------------
        If Not afDeleteWork_MeisaiSearch() Then
            Exit Sub
        End If

        If apblnIsTenpo Then
            '--------------------------------------------------------
            ' 業態と店舗どちらのメニューを参照するか判断する（店舗ログイン時のみ）
            '--------------------------------------------------------
            If Not afGetReferGyotaiMenuFlg(apblnReferGyotaiMenuFlg, aplngReferGyotaiCode) Then
                Exit Sub
            End If

        End If
        
        '参照元を判断
        If apblnIsTenpo And aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then
            '店舗ログイン時かつ「メニュー」検索時は業態メニューと店舗メニューどちらを参照するかで判断
            If apblnReferGyotaiMenuFlg Then
                aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_GYOTAI
            Else
                aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_TENPO
            End If
        Else
            '検索対象の選択値が参照元
            aplngReferChorikouteiKubun = aplngChouriKouteiKubun
        End If

        
        '--------------------------------------------------------
        ' 対象のメニューor半製品を全てワークテーブルに登録
        '--------------------------------------------------------
        If Not afInsertWork_MeisaiSearch() Then
            Exit Sub
        End If
        
        '--------------------------------------------------------
        ' 調理工程表情報を取得し、ワークに反映
        '--------------------------------------------------------
        If apblnIsTenpo Then
            '店舗ログイン時
            If Not afUpdateWork_ChouriKouteihyoInfo_Tenpo() Then
                Exit Sub
            End If
        Else
            '本部ログイン時
            If Not afUpdateWork_ChouriKouteihyoInfo_Honbu() Then
                Exit Sub
            End If
        End If
        

        If Not apblnIsTenpo Then
        '▼本部ログイン時のみ検索項目▼

            If apstrSearchKeyWord <> "" Then
                '--------------------------------------------------------
                ' 検索ワードによる絞り込み（検索ワードを含まないデータを非表示にする）
                '--------------------------------------------------------
                If Not afUpdateWorkNoDispFlg_SearchKeyWord() Then
                    Exit Sub
                End If
            End If
            
            If apblnSearchRecipeShokuzaiCodeFlg or apblnSearchRecipeShokuzaiNameFlg Then
                '--------------------------------------------------------
                ' レシピ食材情報による絞り込み（指定された食材を含まないデータを非表示にする）
                '--------------------------------------------------------

                '（1）レシピ展開が必要なデータの確認、[WM_レシピ展開対象]の登録
                If Not afInsert_RecipeDLLTargetData(xblnRecipeDLLExecuteFlg) Then
                    Exit Sub
                End If
        
        
                If xblnRecipeDLLExecuteFlg Then
                    '（2）レシピ展開を実行
                    If Not afExpandRecipe() Then
                        Exit Sub
                    End If
        
                End If
        
                '（3）レシピ展開の結果で絞込
                 If Not afUpdateWorkNoDispFlg_RecipeShokuzaiInfo() Then
                     Exit Sub
                 End If
            End If

        End If
    
        '--------------------------------------------------------
        ' 画面指定に応じてワークテーブルの行番号を更新
        '--------------------------------------------------------
        If Not afUpdateWork_RowNumber() Then
            Exit Sub
        End If

    ElseIf apstrSourceId = "divWatchTCP130Layer" Then
        '--------------------------------------------------------
        ' ワークテーブルの公開ステータスなどを更新する
        '--------------------------------------------------------
        If Not afUpdateWork_ChouriKouteihyoInfo_Status() Then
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
    
End Sub


Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WC_調理工程表一覧] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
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

Function afGetReferGyotaiMenuFlg(ByRef rblnReferGyotaiMenuFlg, ByRef rlngReferGyotaiCode)
'************************************************************************
'*  関数名      : Function afGetReferGyotaiMenuFlg
'*  機能概要    : 業態と店舗どちらのメニューを参照するか取得する（店舗ログイン時のみ）
'*  引数        : ByRef rblnReferGyotaiMenuFlg：業態メニュー参照ﾌﾗｸﾞ(OUT)
'*              : ByRef rlngReferGyotaiCode：参照業態CD(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 業態メニューも存在しない場合はエラーメッセージを表示
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetReferGyotaiMenuFlg = False

    '初期値セット
    rblnReferGyotaiMenuFlg = False
    rlngReferGyotaiCode = 0

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT [M_店舗].[業態CD]"
    xSql = xSql & "      , ISNULL(TEMP_ﾒﾆｭｰ.[業態CD],0) AS M_ﾒﾆｭｰ存在ﾌﾗｸﾞ"
    xSql = xSql & "      , ISNULL(TEMP_店舗ﾒﾆｭｰ.[店舗CD],0)  AS M_店舗ﾒﾆｭｰ存在ﾌﾗｸﾞ"
    xSql = xSql & "   FROM [M_店舗] WITH(nolock)"
    xSql = xSql & "   LEFT JOIN ("
    xSql = xSql & "        SELECT DISTINCT [企業CD], [業態CD] FROM [M_ﾒﾆｭｰ]"
    xSql = xSql & "        ) TEMP_ﾒﾆｭｰ "
    xSql = xSql & "     ON [M_店舗].[企業CD] = TEMP_ﾒﾆｭｰ.[企業CD] "
    xSql = xSql & "     AND [M_店舗].[業態CD] = TEMP_ﾒﾆｭｰ.[業態CD] "
    xSql = xSql & "   LEFT JOIN ("
    xSql = xSql & "        SELECT DISTINCT [企業CD], [店舗CD] FROM [M_店舗ﾒﾆｭｰ]"
    xSql = xSql & "        ) TEMP_店舗ﾒﾆｭｰ "
    xSql = xSql & "     ON [M_店舗].[企業CD] = TEMP_店舗ﾒﾆｭｰ.[企業CD]"
    xSql = xSql & "     AND [M_店舗].[店舗CD] = TEMP_店舗ﾒﾆｭｰ.[店舗CD]"
    xSql = xSql & "  WHERE [M_店舗].[企業CD] = ? "
    xSql = xSql & "  AND [M_店舗].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetReferGyotaiMenuFlg(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngReferGyotaiCode    = CLng(xDBResult.RecordTbl(0,0))
        If CLng(xDBResult.RecordTbl(2,0)) = 0 Then
            '[M_店舗ﾒﾆｭｰ]が存在しない場合は業態メニューを参照する
            If CLng(xDBResult.RecordTbl(1,0)) = 0 Then
                If aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then
                    '「メニュー」検索時：[M_ﾒﾆｭｰ]も存在しない場合は「参照ﾒﾆｭｰなし」エラー
                    aplngResultCode = P_CON_RESULT_CODE_MENU_DATA_NONE
                    Set xParameterList = Nothing
                    Exit Function
                End If
            Else
                rblnReferGyotaiMenuFlg = True
            End If
        End If
        
        afGetReferGyotaiMenuFlg = True

    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetReferGyotaiMenuFlg(kensakuLoad_meisai.asp):SQL_DATA_NONE", xSql, xParameterList)
        aplngResultCode = G_CON_RESULT_CODE_NG
    Case Else
        'SQL_NG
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
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 対象のメニューor半製品を全てワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : メニュー（半製品）情報以外は初期値で登録
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    
    '[M_ﾒﾆｭｰ分類選択].[Key区分]（0:業態 1:店舗 2:共通）
    Const X_CON_KEY_KUBUN_GYOTAI  = 0
    Const X_CON_KEY_KUBUN_TENPO   = 1
    Const X_CON_KEY_KUBUN_COMMON  = 2

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTmpArray
    Dim xTmpSql
    Dim xTmpDaibunruiCode   '大分類CD（食材大中分類指定検索時に使用）
    Dim xTmpChubunruiCode   '中分類CD（食材大中分類指定検索時に使用）
    Dim xTmpSelAllDaibunrui '中分類CD指定無しが選択された大分類（食材大中分類指定検索時に使用）
   
    
    afInsertWork_MeisaiSearch = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_調理工程表一覧] ( "
    xSql = xSql & "  [SESSIONID]"
    xSql = xSql & "  , [作成日時]"
    xSql = xSql & "  , [サーバー名]"
    xSql = xSql & "  , [企業CD]"
    xSql = xSql & "  , [業態CD]"
    xSql = xSql & "  , [店舗CD]"
    xSql = xSql & "  , [業態店舗名称]"
    xSql = xSql & "  , [ﾒﾆｭｰ区分]"
    xSql = xSql & "  , [ﾒﾆｭｰCD]"
    xSql = xSql & "  , [ﾒﾆｭｰ名称]"
    xSql = xSql & "  , [新旧区分]"
    xSql = xSql & "  , [開始日]"
'   xSql = xSql & "  , [業態ﾒﾆｭｰ用調理工程表存在区分]"
'   xSql = xSql & "  , [作成ステータス]"
'   xSql = xSql & "  , [調理工程表ID]"
'   xSql = xSql & "  , [調理工程区分]"
'   xSql = xSql & "  , [選択レイアウトCD]"
'   xSql = xSql & "  , [選択レイアウト名称]"
'   xSql = xSql & "  , [公開ステータス]"
'   xSql = xSql & "  , [非公開店舗存在区分]"
'   xSql = xSql & "  , [最新調理工程表履歴ID]"
'   xSql = xSql & "  , [履歴数]"
'   xSql = xSql & "  , [調理工程表更新日時]"
'   xSql = xSql & "  , [最終公開日時]"
'   xSql = xSql & "  , [前回公開日時]"
'   xSql = xSql & "  , [表示フラグ]"
'   xSql = xSql & "  , [行番号]"
    xSql = xSql & "  , [公開操作可否検査用日時]"
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "  ? AS SESSIONID"
    xSql = xSql & "  , ? AS 作成日"
    xSql = xSql & "  , ? AS サーバー名"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[企業CD]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[業態CD]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[店舗CD]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[業態店舗名称]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰ区分]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰ名称]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[新旧区分]"
    xSql = xSql & "  , TBL_新旧ﾒﾆｭｰ_半製品情報.[開始日]"
    xSql = xSql & "  , ? AS 公開操作可否検査用日時"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '公開操作可否検査用日時, varchar(19)
    xSql = xSql & " FROM ("
    '参照元に応じたデータをｻﾌﾞｸｴﾘで取得
    Select Case aplngReferChorikouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN
        '半製品
        xSql = xSql & afCreateSubQuery_VM_NewOldHanseihin()
    Case P_CON_CHOURI_KBN_GYOTAI
        '業態メニュー
        xSql = xSql & afCreateSubQuery_VM_NewOldGyotaiMenu()
    Case P_CON_CHOURI_KBN_TENPO
        '店舗メニュー
        xSql = xSql & afCreateSubQuery_VM_NewOldTenpoMenu()
    End Select
    xSql = xSql & " ) AS TBL_新旧ﾒﾆｭｰ_半製品情報"

    If Not apblnIsTenpo And aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then
        '本部ログイン・店舗ﾒﾆｭｰ検索時は店舗セレクトの選択値で絞込
        xSql = xSql & " INNER JOIN (" & cfGetSelectedTenpoSubQuery_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, aplngTenpoKbn, apstrKitenDay, _
                                        aplngLogonKigyoCd, apstrSelTenpo, xParameterList)
        xSql = xSql & "       ) AS WK_店舗"
        xSql = xSql & " ON [WK_店舗].[企業CD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[企業CD]" 
        xSql = xSql & " AND [WK_店舗].[店舗CD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[店舗CD]"
    End If
    
    '--WHERE条件
    '企業CD
    xSql = xSql & " WHERE TBL_新旧ﾒﾆｭｰ_半製品情報.[企業CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    
    Select Case aplngReferChorikouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN
        '半製品

        '食材大中分類コード
        If apstrSelDaiChuBunrui <> "0" Then
            xSql = xSql & " AND ("
            xTmpArray = Split(apstrSelDaiChuBunrui, ",")
            xTmpSelAllDaibunrui = 0
	        For xIdx = 0 To UBound(xTmpArray)
                '--セレクトボックスの選択値を大分類CD,中分類CDに分割
                xTmpDaibunruiCode = cfTryCLng(Mid(xTmpArray(xIdx),9,4),0)
                xTmpChubunruiCode = cfTryCLng(Mid(xTmpArray(xIdx),13,4),0)
                If xIdx = 0 Then
                    If xTmpChubunruiCode = 0 Then
	                    xSql = xSql & " TBL_新旧ﾒﾆｭｰ_半製品情報.[大分類CD] = ?"
                        Call xParameterList.AddNumeric(xTmpDaibunruiCode, 4, 0)   '大分類CD:Numeric(4, 0)
                        xTmpSelAllDaibunrui = xTmpDaibunruiCode
                    Else
                        xSql = xSql & " (TBL_新旧ﾒﾆｭｰ_半製品情報.[大分類CD] = ? AND TBL_新旧ﾒﾆｭｰ_半製品情報.[中分類CD] = ?)"
                        Call xParameterList.AddNumeric(xTmpDaibunruiCode, 4, 0)   '大分類CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xTmpChubunruiCode, 4, 0)   '中分類CD:Numeric(4, 0)
                    End If
                Else
                    If xTmpChubunruiCode = 0 Then
	                    xSql = xSql & " OR TBL_新旧ﾒﾆｭｰ_半製品情報.[大分類CD] = ?"
                        Call xParameterList.AddNumeric(xTmpDaibunruiCode, 4, 0)   '大分類CD:Numeric(4, 0)
                        xTmpSelAllDaibunrui = xTmpDaibunruiCode
                    ElseIf xTmpDaibunruiCode <> xTmpSelAllDaibunrui And xTmpChubunruiCode <> 0 Then
                        '中分類CD指定無しが選ばれていた場合は中分類CDの絞り込みは記載しない
                        xSql = xSql & " OR (TBL_新旧ﾒﾆｭｰ_半製品情報.[大分類CD] = ? AND TBL_新旧ﾒﾆｭｰ_半製品情報.[中分類CD] = ?)"
                        Call xParameterList.AddNumeric(xTmpDaibunruiCode, 4, 0)   '大分類CD:Numeric(4, 0)
                        Call xParameterList.AddNumeric(xTmpChubunruiCode, 4, 0)   '中分類CD:Numeric(4, 0)
                    End If
                End If
	        Next
            xSql = xSql & " )"

        End If
        
        '半製品コード
        Select Case aplngHanseihinCodeShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrHanseihinCodeFrom <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] = ?"
                Call xParameterList.AddVarchar(apstrHanseihinCodeFrom, 13)    '半製品CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrHanseihinCodeFrom <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] LIKE ?"
                Call xParameterList.AddVarchar(apstrHanseihinCodeFrom & "%", 14) '半製品CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrHanseihinCodeFrom <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] >= ?"
                Call xParameterList.AddVarchar(apstrHanseihinCodeFrom, 13)    '半製品CD:varchar(13)
            End If
            If apstrHanseihinCodeTo <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] <= ?"
                Call xParameterList.AddVarchar(apstrHanseihinCodeTo, 13)      '半製品CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrHanseihinCode <> "" Then
                xTmpArray = Split(apstrHanseihinCode, vbLf)
                For xIdx = 0 To UBound(xTmpArray)
	                If (xIdx = 0) Then
	                    xTmpSql = "?"
	                Else
	                    xTmpSql = xTmpSql & ",?"
	                End If
	                Call xParameterList.AddVarchar(Trim(xTmpArray(xIdx)), 20)        '半製品CD:varchar(13)
	            Next
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] IN (" & xTmpSql & ")"
                
            End If
        End Select
        
        '半製品名称
        If apstrHanseihinName <> "" Then
            xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰ名称] LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrHanseihinName & "%", 52)  '半製品名称, varchar(50)
        End If
        
        
        
    Case P_CON_CHOURI_KBN_GYOTAI,P_CON_CHOURI_KBN_TENPO
        'メニュー

        If aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_GYOTAI Then
            '業態CD
            If apblnIsTenpo Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[業態CD] = ?"
                Call xParameterList.AddNumeric(aplngReferGyotaiCode, 4, 0)   '業態CD:Numeric(4, 0)
            Else
                If apstrSelGyotai <> "0" Then
                    xTmpArray = Split(apstrSelGyotai, ",")
	                For xIdx = 0 To UBound(xTmpArray)
	                    If (xIdx = 0) Then
	                        xTmpSql = "?"
	                    Else
	                        xTmpSql = xTmpSql & ",?"
	                    End If
	                    Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
	                Next
                    xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[業態CD] in (" & xTmpSql & ")"
                End If
            End If
        
        Else
            '店舗CD
            If apblnIsTenpo Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[店舗CD] = ?"
                Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
            End If
        End If
        
        'メニューグループ
        If apstrSelMenuGroup <> "0" Then
            xTmpArray = Split(apstrSelMenuGroup, ",")
	        For xIdx = 0 To UBound(xTmpArray)
	            If (xIdx = 0) Then
	                xTmpSql = "?"
	            Else
	                xTmpSql = xTmpSql & ",?"
	            End If
	            Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
	        Next
            xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[メニューグループCD] in (" & xTmpSql & ")"
        End If
        
        'メニュー部門
        If apstrSelMenuBumon <> "0" Then
            xTmpArray = Split(apstrSelMenuBumon, ",")
	        For xIdx = 0 To UBound(xTmpArray)
	            If (xIdx = 0) Then
	                xTmpSql = "?"
	            Else
	                xTmpSql = xTmpSql & ",?"
	            End If
	            Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
	        Next
            xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[メニュー部門CD] in (" & xTmpSql & ")"
        End If
        
        'メニュー分類1
        If apstrSelMenuBunrui1 <> "0" Then
            xTmpArray = Split(apstrSelMenuBunrui1, ",")
	        For xIdx = 0 To UBound(xTmpArray)
	            If (xIdx = 0) Then
	                xTmpSql = "?"
	            Else
	                xTmpSql = xTmpSql & ",?"
	            End If
	            Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
	        Next
            xSql = xSql & " AND EXISTS ("
            xSql = xSql & " SELECT * FROM [M_ﾒﾆｭｰ分類選択]"
            xSql = xSql & " WHERE [企業CD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[企業CD]"
            xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 1"
            xSql = xSql & " AND [ﾒﾆｭｰ分類CD] in (" & xTmpSql & ")"
            xSql = xSql & " AND [ﾒﾆｭｰCD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD]"
            If aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_GYOTAI Then
                xSql = xSql & " AND [Key区分] in (" & X_CON_KEY_KUBUN_GYOTAI & "," & X_CON_KEY_KUBUN_COMMON & ")"
                xSql = xSql & " AND [KeyCD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[業態CD]"
            Else
                xSql = xSql & " AND (([Key区分] = " & X_CON_KEY_KUBUN_TENPO & " AND [KeyCD] =  TBL_新旧ﾒﾆｭｰ_半製品情報.[店舗CD])"
                xSql = xSql & "     OR ([Key区分] = " & X_CON_KEY_KUBUN_COMMON & " AND [KeyCD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[業態CD]))"
            End If
            xSql = xSql & " )"
        End If
        
        'メニュー分類2
        If apstrSelMenuBunrui2 <> "0" Then
            xTmpArray = Split(apstrSelMenuBunrui2, ",")
	        For xIdx = 0 To UBound(xTmpArray)
	            If (xIdx = 0) Then
	                xTmpSql = "?"
	            Else
	                xTmpSql = xTmpSql & ",?"
	            End If
	            Call xParameterList.AddNumeric(xTmpArray(xIdx), 4, 0)
	        Next
            xSql = xSql & " AND EXISTS ("
            xSql = xSql & " SELECT * FROM [M_ﾒﾆｭｰ分類選択]"
            xSql = xSql & " WHERE [企業CD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[企業CD]"
            xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 2"
            xSql = xSql & " AND [ﾒﾆｭｰ分類CD] in (" & xTmpSql & ")"
            xSql = xSql & " AND [ﾒﾆｭｰCD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD]"
            If aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_GYOTAI Then
                xSql = xSql & " AND [Key区分] in (" & X_CON_KEY_KUBUN_GYOTAI & "," & X_CON_KEY_KUBUN_COMMON & ")"
                xSql = xSql & " AND [KeyCD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[業態CD]"
            Else
                xSql = xSql & " AND (([Key区分] = " & X_CON_KEY_KUBUN_TENPO & " AND [KeyCD] =  TBL_新旧ﾒﾆｭｰ_半製品情報.[店舗CD])"
                xSql = xSql & "     OR ([Key区分] = " & X_CON_KEY_KUBUN_COMMON & " AND [KeyCD] = TBL_新旧ﾒﾆｭｰ_半製品情報.[業態CD]))"
            End If
            xSql = xSql & " )"
        End If
        
        'メニューコード
        Select Case aplngMenuCodeShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrMenuCodeFrom <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] = ?"
                Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)    'ﾒﾆｭｰCD:varchar(20)
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrMenuCodeFrom <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] LIKE ?"
                Call xParameterList.AddVarchar(apstrMenuCodeFrom & "%", 21) 'ﾒﾆｭｰCD:varchar(20)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrMenuCodeFrom <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] >= ?"
                Call xParameterList.AddVarchar(apstrMenuCodeFrom, 20)    'ﾒﾆｭｰCD:varchar(20)
            End If
            If apstrMenuCodeTo <> "" Then
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] <= ?"
                Call xParameterList.AddVarchar(apstrMenuCodeTo, 20)      'ﾒﾆｭｰCD:varchar(20)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrMenuCode <> "" Then
                xTmpArray = Split(apstrMenuCode, vbLf)
                For xIdx = 0 To UBound(xTmpArray)
	                If (xIdx = 0) Then
	                    xTmpSql = "?"
	                Else
	                    xTmpSql = xTmpSql & ",?"
	                End If
	                Call xParameterList.AddVarchar(Trim(xTmpArray(xIdx)), 20)        'ﾒﾆｭｰCD:varchar(20)
	            Next
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰCD] IN (" & xTmpSql & ")"
                
            End If
        End Select
        
        'メニュー名称(登録が無いものは表示対象外)
        xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰ名称] <> ''"
        If apstrMenuName <> "" Then
            xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[ﾒﾆｭｰ名称] LIKE ?"
            Call xParameterList.AddVarchar("%" & apstrMenuName & "%", 52)  'ﾒﾆｭｰ名称, varchar(50)
        End If
        
        


    End Select

    '基準日時点の取扱
    If apblnBeforeUsing Then
        If apblnNowUsing Then
            If apblnEndUsing Then
                'すべてチェック→条件指定なし
            Else
                '取扱前＆取扱中
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[終了日] >= ? "
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
            End If
        Else
            If apblnEndUsing Then
                '取扱前＆終了
                xSql = xSql & " AND (TBL_新旧ﾒﾆｭｰ_半製品情報.[開始日] > ? OR TBL_新旧ﾒﾆｭｰ_半製品情報.[終了日] < ? )"
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
            Else
                '取扱前
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[開始日] > ? "
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
            End If
        End If
    Else
        If apblnNowUsing Then
            If apblnEndUsing Then
                '取扱中＆終了
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[開始日] <= ? "
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
            Else
                '取扱中
                xSql = xSql & " AND (TBL_新旧ﾒﾆｭｰ_半製品情報.[開始日] <= ? AND TBL_新旧ﾒﾆｭｰ_半製品情報.[終了日] >= ? )"
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
            End If
        Else
            If apblnEndUsing Then
                '終了
                xSql = xSql & " AND TBL_新旧ﾒﾆｭｰ_半製品情報.[終了日] < ? "
                Call xParameterList.AddVarchar(apdateKijunDate, 10)        '基準日:varchar(10)
            End If
        End If
    End If
    

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

    
End Function

Function afUpdateWork_ChouriKouteihyoInfo_Honbu()
'************************************************************************
'*  関数名      : Function afUpdateWork_ChouriKouteihyoInfo_Honbu
'*  機能概要    : 調理工程表情報を取得し、ワークに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 本部ログイン時に使用
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTempORFlg  '作成済みデータの条件追加に利用
    Dim xTempUpdateDateTo   '最終更新日付To

    afUpdateWork_ChouriKouteihyoInfo_Honbu = False

    xTempORFlg = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表一覧] SET"
    xSql = xSql & " [作成ステータス] = CASE WHEN [C_調理工程表].[調理工程表ID] IS NULL "
    xSql = xSql & "                      THEN 0 "
    xSql = xSql & "                      ELSE CASE WHEN [C_調理工程表].[作成日時] = '' AND [C_一時保存_調理工程表].[調理工程表ID] IS NOT NULL "
    xSql = xSql & "                        THEN 1 "
    xSql = xSql & "                        WHEN [C_調理工程表].[作成日時] <> '' AND [C_一時保存_調理工程表].[調理工程表ID] IS NULL "
    xSql = xSql & "                        THEN 2 "
    xSql = xSql & "                        WHEN [C_調理工程表].[作成日時] <> '' AND [C_一時保存_調理工程表].[調理工程表ID] IS NOT NULL "
    xSql = xSql & "                        THEN 3 "
    xSql = xSql & "                        END "
    xSql = xSql & "                      END "
    If aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then
        xSql = xSql & " , [業態ﾒﾆｭｰ用調理工程表存在区分] = CASE WHEN TBL_業態調理工程表.調理工程表ID IS NULL "
        xSql = xSql & "                             THEN 0 "
        xSql = xSql & "                             ELSE 1 "
        xSql = xSql & "                             END"
    End If
    xSql = xSql & " , [調理工程表ID] = ISNULL([C_調理工程表].[調理工程表ID], 0)"
    xSql = xSql & " , [調理工程区分] = ISNULL([C_調理工程表].[調理工程区分], 0)"
    xSql = xSql & " , [選択レイアウトCD] = ISNULL(ISNULL([C_一時保存_調理工程表].[選択レイアウトCD], [C_調理工程表].[選択レイアウトCD]), 0)"
    xSql = xSql & " , [選択レイアウト名称] = ISNULL([M_調理工程帳票レイアウト].[レイアウト名称],'')"
    xSql = xSql & " , [公開ステータス] = ISNULL([C_調理工程表].[公開ステータス], 0)"
    xSql = xSql & " , [非公開店舗存在区分] = CASE WHEN TEMP_調理工程表非公開店舗.調理工程表ID IS NULL "
    xSql = xSql & "                             THEN 0 "
    xSql = xSql & "                             ELSE 1 "
    xSql = xSql & "                             END"
    xSql = xSql & " , [最新調理工程表履歴ID] = ISNULL(TEMP_調理工程表_最新履歴.[最新調理工程表履歴ID], 0)"
    xSql = xSql & " , [履歴数] = ISNULL(TEMP_履歴_調理工程表_集計情報.[履歴数], 0)"
    xSql = xSql & " , [調理工程表更新日時] = ISNULL([C_調理工程表].[更新日付], '')"
    xSql = xSql & " , [最終公開日時] = ISNULL([C_調理工程表].[公開日時], '')"
    xSql = xSql & " , [表示フラグ] = 1"

    xSql = xSql & " FROM [WC_調理工程表一覧] "
    
    '--調理工程表情報
    xSql = xSql & "  LEFT JOIN [C_調理工程表] "
    xSql = xSql & "    ON [C_調理工程表].[企業CD] = [WC_調理工程表一覧].[企業CD] "
    If aplngChouriKouteiKubun <> P_CON_CHOURI_KBN_TENPO Then
        xSql = xSql & "    AND [C_調理工程表].[業態CD] = [WC_調理工程表一覧].[業態CD] "
    End If
    xSql = xSql & "    AND [C_調理工程表].[店舗CD] = [WC_調理工程表一覧].[店舗CD] "
    xSql = xSql & "    AND [C_調理工程表].[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
    xSql = xSql & "    AND [C_調理工程表].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
    xSql = xSql & "    AND [C_調理工程表].[新旧区分] = [WC_調理工程表一覧].[新旧区分] "

    If aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then
        xSql = xSql & "  LEFT JOIN [C_調理工程表] AS TBL_業態調理工程表"
        xSql = xSql & "    ON TBL_業態調理工程表.[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "    AND TBL_業態調理工程表.[業態CD] = [WC_調理工程表一覧].[業態CD] "
        xSql = xSql & "    AND TBL_業態調理工程表.[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
        xSql = xSql & "    AND TBL_業態調理工程表.[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "    AND TBL_業態調理工程表.[新旧区分] = [WC_調理工程表一覧].[新旧区分] "
    End If

    '--一時保存情報
    xSql = xSql & "  LEFT JOIN [C_一時保存_調理工程表] "
    xSql = xSql & "    ON [C_一時保存_調理工程表].[調理工程表ID] = [C_調理工程表].[調理工程表ID]"

    '--レイアウト情報
    xSql = xSql & "  LEFT JOIN [M_調理工程帳票レイアウト] "
    xSql = xSql & "    ON ISNULL([C_一時保存_調理工程表].[選択レイアウトCD], [C_調理工程表].[選択レイアウトCD]) = [M_調理工程帳票レイアウト].[レイアウトCD]"

    '--非公開店舗情報
    xSql = xSql & "  LEFT JOIN ("
    xSql = xSql & "    SELECT DISTINCT [調理工程表ID] "
    xSql = xSql & "    FROM [C_調理工程表非公開店舗] "
    xSql = xSql & "    WHERE EXISTS( "
    xSql = xSql & "        SELECT * FROM [M_店舗詳細] "
    xSql = xSql & "        WHERE 企業CD = ? "
    xSql = xSql & "          AND 店舗CD = [C_調理工程表非公開店舗].[店舗CD] "
    xSql = xSql & "          AND [ASPITﾃﾞｰﾀ終了日付] >= ?"
    xSql = xSql & "      )"
    xSql = xSql & "  ) AS TEMP_調理工程表非公開店舗 "
    xSql = xSql & "    ON TEMP_調理工程表非公開店舗.調理工程表ID = [C_調理工程表].[調理工程表ID] "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
    Call xParameterList.AddVarchar(Left(cfSetDatetime(), 10), 10)  'システム日付:Varchar(10, 0)

    '--履歴情報
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT [調理工程表ID]"
    xSql = xSql & "      , COUNT([調理工程表履歴ID]) AS 履歴数"
    xSql = xSql & "	     , MAX(公開日時) AS 最終公開日時 "
    xSql = xSql & "    FROM [C_履歴_調理工程表] "
    xSql = xSql & "    WHERE [個別店舗用店舗CD] = 0 "
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      [調理工程表ID]"
    xSql = xSql & "  ) AS TEMP_履歴_調理工程表_集計情報 "
    xSql = xSql & "    ON TEMP_履歴_調理工程表_集計情報.[調理工程表ID] = [C_調理工程表].[調理工程表ID] "

    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT [調理工程表ID]"
    xSql = xSql & "	    ,[公開日時]"
    xSql = xSql & "     , [調理工程表履歴ID] AS 最新調理工程表履歴ID"
    xSql = xSql & "    FROM [C_履歴_調理工程表] "
    xSql = xSql & "    WHERE [個別店舗用店舗CD] = 0 "
    xSql = xSql & "  ) AS TEMP_調理工程表_最新履歴 "
    xSql = xSql & "    ON TEMP_調理工程表_最新履歴.[調理工程表ID] = TEMP_履歴_調理工程表_集計情報.[調理工程表ID]"
    xSql = xSql & "	   AND TEMP_調理工程表_最新履歴.[公開日時] = TEMP_履歴_調理工程表_集計情報.[最終公開日時] "

    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    '調理工程表検索対象
    Select Case aplngKouteihyoSearchTarget
    Case P_CON_KOUTEIHYO_SEARCH_TARGET_ALL
        '全て⇒絞り込みなし
    Case P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED
        '未作成
        Select Case aplngNotCreated_TemporarySaveKubun
        Case P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP
            '一時保存含む
            xSql = xSql & " AND ("
            xSql = xSql & "     [C_調理工程表].[調理工程表ID] IS NULL "
            xSql = xSql & "     OR ([C_調理工程表].[調理工程表ID] IS NOT NULL AND [C_調理工程表].[作成日時] = '')"
            xSql = xSql & " )"
        Case P_CON_TEMPORARY_SAVE_KUBUN_NOT_INCLUDE_TEMP
            '一時保存含まない
            xSql = xSql & " AND [C_調理工程表].[調理工程表ID] IS NULL"
        Case P_CON_TEMPORARY_SAVE_KUBUN_TEMP_ONLY
            '一時保存のみ
            xSql = xSql & " AND ([C_調理工程表].[調理工程表ID] IS NOT NULL AND [C_調理工程表].[作成日時] = '')"
        End Select

    Case P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED
        '作成済
        xSql = xSql & " AND ("
        xSql = xSql & "     [C_調理工程表].[作成日時] <> ''"
        xSql = xSql & "     AND ("
        If apblnCreatedStatus_ExistTemp Then
            '一時保存データ有
            xSql = xSql & "     [C_一時保存_調理工程表].[調理工程表ID] IS NOT NULL "
            xTempORFlg = True
        End If
        If apblnCreatedStatus_Complete_Open Then
            '作成完了[公開中]
            xSql = xSql & cfIIf(xTempORFlg, " OR","")
            xSql = xSql & "     [C_調理工程表].[公開ステータス] IN (?, ?)"
            Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI, 1, 0)   '公開ステータス:Numeric(1, 0)
            Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST, 1, 0)   '公開ステータス:Numeric(1, 0)
            xTempORFlg = True
        End If
        If apblnCreatedStatus_Complete_NotOpenLatest Then
            '作成完了[最新データ未公開]
            xSql = xSql & cfIIf(xTempORFlg, " OR","")
            xSql = xSql & "     [C_調理工程表].[公開ステータス] = ?"
            Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST, 1, 0)   '公開ステータス:Numeric(1, 0)
            xTempORFlg = True
        End If
        If apblnCreatedStatus_Complete_NotOpen Then
            '作成完了[未公開]
            xSql = xSql & cfIIf(xTempORFlg, " OR","")
            xSql = xSql & "     [C_調理工程表].[公開ステータス] = ?"
            Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_MIKOUKAI, 1, 0)              '公開ステータス:Numeric(1, 0)
            xTempORFlg = True
        End If
        If apblnCreatedStatus_StopOpening Then
            '作成完了[公開停止]
            xSql = xSql & cfIIf(xTempORFlg, " OR","")
            xSql = xSql & "     [C_調理工程表].[公開ステータス] IN (?, ?)"
            Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_STOP_KOUKAI_EXIST_LATEST, 1, 0)   '公開ステータス:Numeric(1, 0)
            Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_STOP_KOUKAI, 1, 0)   '公開ステータス:Numeric(1, 0)
        End If
        xSql = xSql & "     )"
        xSql = xSql & " )"
    End Select

    '調理工程表レイアウト
    If aplngKouteihyoLayoutCode <> 0 Then
        xSql = xSql & " AND ISNULL(ISNULL([C_一時保存_調理工程表].[選択レイアウトCD], [C_調理工程表].[選択レイアウトCD]), 0) = ?"
        Call xParameterList.AddNumeric(aplngKouteihyoLayoutCode, 4, 0)   '選択レイアウトCD:Numeric(4, 0)
    End If

    '最終更新日
    If apdateLatestUpdateDateFrom <> "" Then
        xSql = xSql & " AND ([C_調理工程表].[調理工程表ID] IS NULL OR [C_調理工程表].[更新日付] >= ?)"
        Call xParameterList.AddVarchar(apdateLatestUpdateDateFrom & " 00:00:00", 19)      '最終更新日付From, varchar(19)
    End If
    If apdateLatestUpdateDateTo <> "" Then
        xTempUpdateDateTo = cfFormatDateYMD(DateAdd("d", 1, apdateLatestUpdateDateTo))
        xSql = xSql & " AND ([C_調理工程表].[調理工程表ID] IS NULL OR [C_調理工程表].[更新日付] < ?)"
        Call xParameterList.AddVarchar(xTempUpdateDateTo & " 00:00:00", 19)       '最終更新日付To, varchar(19)
    End If


    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_ChouriKouteihyoInfo_Honbu(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_ChouriKouteihyoInfo_Honbu = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afUpdateWork_ChouriKouteihyoInfo_Status()
'************************************************************************
'*  関数名      : Function afUpdateWork_ChouriKouteihyoInfo_Status
'*  機能概要    : ワークテーブルの公開ステータスなどを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_ChouriKouteihyoInfo_Status = False
    
    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表一覧] SET"
    xSql = xSql & " [公開ステータス] = TMP.公開ステータス"
    xSql = xSql & ",[最新調理工程表履歴ID] = TMP.最新調理工程表履歴ID"
    xSql = xSql & ",[履歴数] = TMP.履歴数"
    xSql = xSql & ",[調理工程表更新日時] = TMP.調理工程表更新日時"
    xSql = xSql & ",[最終公開日時] = TMP.最終公開日時"
    xSql = xSql & ",[公開操作可否検査用日時] = ?"
    Call xParameterList.AddVarchar(cfSetDatetime(), 19) '公開操作可否検査用日時, varchar(19)
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_調理工程表一覧].[SESSIONID]"
    xSql = xSql & ",[WC_調理工程表一覧].[作成日時]"
    xSql = xSql & ",[WC_調理工程表一覧].[サーバー名]"
    xSql = xSql & ",[WC_調理工程表一覧].[行番号]"
    xSql = xSql & ",ISNULL([C_調理工程表].[公開ステータス], 0) AS 公開ステータス"
    xSql = xSql & ",ISNULL(TEMP_調理工程表_最新履歴.[調理工程表履歴ID], 0) AS 最新調理工程表履歴ID"
    xSql = xSql & ",ISNULL(TEMP_履歴_調理工程表_集計情報.[履歴数], 0) AS 履歴数"
    xSql = xSql & ",ISNULL([C_調理工程表].[更新日付], '') AS 調理工程表更新日時"
    xSql = xSql & ",ISNULL([C_調理工程表].[公開日時], '') AS 最終公開日時"
    xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [C_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " ON [C_調理工程表].[企業CD] = [WC_調理工程表一覧].[企業CD]"
    xSql = xSql & " AND ([C_調理工程表].[業態CD] = [WC_調理工程表一覧].[業態CD] OR [WC_調理工程表一覧].[調理工程区分] = 3)"
    xSql = xSql & " AND [C_調理工程表].[店舗CD] = [WC_調理工程表一覧].[店舗CD]"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分]"
    xSql = xSql & " AND [C_調理工程表].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND [C_調理工程表].[新旧区分] = [WC_調理工程表一覧].[新旧区分]"
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "(SELECT"
    xSql = xSql & " [調理工程表ID]"
    xSql = xSql & ",COUNT([調理工程表履歴ID]) AS 履歴数"
    xSql = xSql & ",MAX(公開日時) AS 最終公開日時"
    xSql = xSql & " FROM [C_履歴_調理工程表] WITH(NOLOCK)"
    xSql = xSql & " WHERE [個別店舗用店舗CD] = 0"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [調理工程表ID]"
    xSql = xSql & ") AS TEMP_履歴_調理工程表_集計情報"
    xSql = xSql & " ON TEMP_履歴_調理工程表_集計情報.[調理工程表ID] = [C_調理工程表].[調理工程表ID]"
    xSql = xSql & " LEFT JOIN [C_履歴_調理工程表] AS TEMP_調理工程表_最新履歴 WITH(NOLOCK)"
    xSql = xSql & " ON TEMP_調理工程表_最新履歴.[調理工程表ID] = TEMP_履歴_調理工程表_集計情報.[調理工程表ID]"
    xSql = xSql & " AND TEMP_調理工程表_最新履歴.[公開日時] = TEMP_履歴_調理工程表_集計情報.最終公開日時"
    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[行番号] BETWEEN ? AND ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 5, 0)        '行番号, numeric(5, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 5, 0)          '行番号, numeric(5, 0)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = TMP.[サーバー名]"
    xSql = xSql & " AND [WC_調理工程表一覧].[行番号] = TMP.[行番号]"
    
    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_ChouriKouteihyoInfo_Status(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_ChouriKouteihyoInfo_Status = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_ChouriKouteihyoInfo_Tenpo()
'************************************************************************
'*  関数名      : Function afUpdateWork_ChouriKouteihyoInfo_Tenpo
'*  機能概要    : 調理工程表情報を取得し、ワークに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 店舗ログイン時に使用
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xTempUpdateDateTo   '最終更新日付To

    afUpdateWork_ChouriKouteihyoInfo_Tenpo = False

    Set xParameterList = New ParameterList

    '最新履歴データの取得
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表一覧] SET"
    xSql = xSql & "  [作成ステータス] = TEMPTABLE.[作成ステータス]"
    xSql = xSql & " ,[調理工程表ID] = TEMPTABLE.[調理工程表ID]"
    xSql = xSql & " ,[調理工程区分] = TEMPTABLE.[調理工程区分]"
    xSql = xSql & " ,[公開ステータス] = TEMPTABLE.[公開ステータス]"
    xSql = xSql & " ,[最新調理工程表履歴ID] = TEMPTABLE.[最新調理工程表履歴ID]"
    xSql = xSql & " ,[履歴数] = TEMPTABLE.[履歴数]"
    xSql = xSql & " ,[最終公開日時] = TEMPTABLE.[最終公開日時]"
    xSql = xSql & " ,[表示フラグ] = TEMPTABLE.[表示フラグ]"

    xSql = xSql & "FROM ("
    xSql = xSql & "    SELECT"
    xSql = xSql & "      WORK.[SESSIONID]"
    xSql = xSql & "      , WORK.[作成日時]"
    xSql = xSql & "      , WORK.[サーバー名]"
    xSql = xSql & "      , WORK.[企業CD]"
    xSql = xSql & "      , WORK.[業態CD]"
    xSql = xSql & "      , WORK.[店舗CD]"
    xSql = xSql & "      , WORK.[ﾒﾆｭｰ区分]"
    xSql = xSql & "      , WORK.[ﾒﾆｭｰCD]"
    xSql = xSql & "      , WORK.[新旧区分]"
    xSql = xSql & "      , ? AS 作成ステータス"
    Call xParameterList.AddNumeric(P_CON_CREATE_STATUS_CREATED, 1, 0)   '作成ステータス:Numeric(1, 0)   '『作成完了』固定で登録
    xSql = xSql & "      , TEMP_調理工程表_最新履歴.[調理工程表ID]"
    xSql = xSql & "      , TEMP_調理工程表_最新履歴.[調理工程区分]"
    xSql = xSql & "      , [C_調理工程表].[公開ステータス]"
    xSql = xSql & "      , TEMP_調理工程表_最新履歴.[調理工程表履歴ID] AS 最新調理工程表履歴ID"
    xSql = xSql & "      , TEMP_履歴_調理工程表_集計情報.[履歴数]"
    xSql = xSql & "      , TEMP_調理工程表_最新履歴.[公開日時] AS 最終公開日時"
    xSql = xSql & "      , 1 AS 表示フラグ "
    
    xSql = xSql & "    FROM [WC_調理工程表一覧] AS WORK "

    '--履歴情報（必須）
    Select Case aplngReferChorikouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN
        '半製品
        xSql = xSql & "  INNER JOIN ( "
        xSql = xSql & "     SELECT"
        xSql = xSql & "       [企業CD]"
        xSql = xSql & "     , [業態CD]"
        xSql = xSql & "     , [店舗CD]"
        xSql = xSql & "     , [ﾒﾆｭｰCD]"
        xSql = xSql & "     , [ﾒﾆｭｰ区分]"
        xSql = xSql & "     , [新旧区分]"
        xSql = xSql & "     , COUNT([調理工程表履歴ID]) AS 履歴数"
        xSql = xSql & "     , MAX(公開日時) AS 最終公開日時 "
        xSql = xSql & "     FROM [C_履歴_調理工程表] WITH(NOLOCK)"
        '個別店舗用のデータが存在する場合はそちらを優先して取得する
        xSql = xSql & "     WHERE EXISTS( "
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM ("
        xSql = xSql & "             SELECT"
        xSql = xSql & "                 TMP.[調理工程表ID]"
        xSql = xSql & "                 , TMP.[公開日時]"
        xSql = xSql & "                 , MAX(TMP.[個別店舗用店舗CD]) AS 個別店舗用店舗CD "
        xSql = xSql & "             FROM [C_履歴_調理工程表] AS TMP "
        xSql = xSql & "             WHERE TMP.[企業CD] = ? "
        xSql = xSql & "               AND TMP.[個別店舗用店舗CD] in (0, ?) "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD, Numeric(4, 0)
        xSql = xSql & "             GROUP BY"
        xSql = xSql & "                 [調理工程表ID]"
        xSql = xSql & "                 , [公開日時]"
        xSql = xSql & "         ) AS TEMP_個別店舗CD取得用工程表履歴 "
        xSql = xSql & "         WHERE TEMP_個別店舗CD取得用工程表履歴.[調理工程表ID] = [C_履歴_調理工程表].[調理工程表ID] "
        xSql = xSql & "           AND TEMP_個別店舗CD取得用工程表履歴.[個別店舗用店舗CD] = [C_履歴_調理工程表].[個別店舗用店舗CD] "
        xSql = xSql & "           AND TEMP_個別店舗CD取得用工程表履歴.[公開日時] = [C_履歴_調理工程表].[公開日時]"
        xSql = xSql & "     ) "
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "       [企業CD]"
        xSql = xSql & "     , [業態CD]"
        xSql = xSql & "     , [店舗CD]"
        xSql = xSql & "     , [ﾒﾆｭｰCD]"
        xSql = xSql & "     , [ﾒﾆｭｰ区分]"
        xSql = xSql & "     , [新旧区分]"
        xSql = xSql & "  ) AS TEMP_履歴_調理工程表_集計情報 "
        xSql = xSql & "    ON TEMP_履歴_調理工程表_集計情報.[企業CD] = WORK.[企業CD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[業態CD] = WORK.[業態CD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[店舗CD] = WORK.[店舗CD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰ区分] = WORK.[ﾒﾆｭｰ区分] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[新旧区分] = WORK.[新旧区分] "
        
        xSql = xSql & "  INNER JOIN [C_履歴_調理工程表] AS TEMP_調理工程表_最新履歴 WITH(NOLOCK)"
        xSql = xSql & "	    ON TEMP_調理工程表_最新履歴.[公開日時] = TEMP_履歴_調理工程表_集計情報.[最終公開日時] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[企業CD] = TEMP_履歴_調理工程表_集計情報.[企業CD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[業態CD] = TEMP_履歴_調理工程表_集計情報.[業態CD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[店舗CD] = TEMP_履歴_調理工程表_集計情報.[店舗CD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[ﾒﾆｭｰ区分] = TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰ区分] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[ﾒﾆｭｰCD] = TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰCD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[新旧区分] = TEMP_履歴_調理工程表_集計情報.[新旧区分] "
        '個別店舗用のデータが存在する場合はそちらを優先して取得する
        xSql = xSql & "    AND EXISTS ("
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM ("
        xSql = xSql & "             SELECT"
        xSql = xSql & "                 TMP.[調理工程表ID]"
        xSql = xSql & "                 , TMP.[公開日時]"
        xSql = xSql & "                 , MAX(TMP.[個別店舗用店舗CD]) AS 個別店舗用店舗CD "
        xSql = xSql & "             FROM [C_履歴_調理工程表] AS TMP "
        xSql = xSql & "             WHERE TMP.[企業CD] = ? "
        xSql = xSql & "               AND TMP.[個別店舗用店舗CD] in (0, ?) "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD, Numeric(4, 0)
        xSql = xSql & "             GROUP BY"
        xSql = xSql & "                 [調理工程表ID]"
        xSql = xSql & "                 , [公開日時]"
        xSql = xSql & "         ) AS TEMP_個別店舗CD取得用工程表履歴 "
        xSql = xSql & "         WHERE TEMP_個別店舗CD取得用工程表履歴.[調理工程表ID] = TEMP_調理工程表_最新履歴.[調理工程表ID] "
        xSql = xSql & "           AND TEMP_個別店舗CD取得用工程表履歴.[個別店舗用店舗CD] = TEMP_調理工程表_最新履歴.[個別店舗用店舗CD] "
        xSql = xSql & "           AND TEMP_個別店舗CD取得用工程表履歴.[公開日時] = TEMP_調理工程表_最新履歴.[公開日時]"
        xSql = xSql & "     ) "
    Case P_CON_CHOURI_KBN_GYOTAI
        '業態
        xSql = xSql & "  INNER JOIN ( "
        xSql = xSql & "     SELECT"
        xSql = xSql & "       [企業CD]"
        xSql = xSql & "     , [業態CD]"
        xSql = xSql & "     , [ﾒﾆｭｰCD]"
        xSql = xSql & "     , [ﾒﾆｭｰ区分]"
        xSql = xSql & "     , [新旧区分]"
        xSql = xSql & "     , COUNT([調理工程表履歴ID]) AS 履歴数"
        xSql = xSql & "     , MAX(公開日時) AS 最終公開日時 "
        xSql = xSql & "     FROM [C_履歴_調理工程表] WITH(NOLOCK)"
        xSql = xSql & "     WHERE [企業CD] = ?"
        xSql = xSql & "       AND ([店舗CD] = 0 AND [個別店舗用店舗CD] = 0)"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)        
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "       [企業CD]"
        xSql = xSql & "     , [業態CD]"
        xSql = xSql & "     , [ﾒﾆｭｰCD]"
        xSql = xSql & "     , [ﾒﾆｭｰ区分]"
        xSql = xSql & "     , [新旧区分]"
        xSql = xSql & "  ) AS TEMP_履歴_調理工程表_集計情報 "
        xSql = xSql & "    ON TEMP_履歴_調理工程表_集計情報.[企業CD] = WORK.[企業CD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[業態CD] = WORK.[業態CD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰ区分] = WORK.[ﾒﾆｭｰ区分] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[新旧区分] = WORK.[新旧区分] "
        
        xSql = xSql & "  INNER JOIN [C_履歴_調理工程表] AS TEMP_調理工程表_最新履歴 WITH(NOLOCK)"
        xSql = xSql & "	    ON TEMP_調理工程表_最新履歴.[公開日時] = TEMP_履歴_調理工程表_集計情報.[最終公開日時] "
        xSql = xSql & "    AND (TEMP_調理工程表_最新履歴.[個別店舗用店舗CD] = 0 AND TEMP_調理工程表_最新履歴.[店舗CD] = 0) "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[企業CD] = TEMP_履歴_調理工程表_集計情報.[企業CD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[業態CD] = TEMP_履歴_調理工程表_集計情報.[業態CD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[ﾒﾆｭｰ区分] = TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰ区分] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[ﾒﾆｭｰCD] = TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰCD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[新旧区分] = TEMP_履歴_調理工程表_集計情報.[新旧区分] "        
    Case P_CON_CHOURI_KBN_TENPO
        '店舗
        xSql = xSql & "  INNER JOIN ( "
        xSql = xSql & "     SELECT"
        xSql = xSql & "       [企業CD]"
        xSql = xSql & "     , CASE WHEN [店舗CD] = 0 THEN [個別店舗用店舗CD] ELSE [店舗CD] END AS 店舗CD"
        xSql = xSql & "     , [ﾒﾆｭｰCD]"
        xSql = xSql & "     , [ﾒﾆｭｰ区分]"
        xSql = xSql & "     , [新旧区分]"
        xSql = xSql & "     , COUNT([調理工程表履歴ID]) AS 履歴数"
        xSql = xSql & "     , MAX(公開日時) AS 最終公開日時 "
        xSql = xSql & "     FROM [C_履歴_調理工程表] WITH(NOLOCK)"
        xSql = xSql & "     WHERE [企業CD] = ?"
        xSql = xSql & "       AND ("
        xSql = xSql & "         [店舗CD] = ?"
        xSql = xSql & "         OR ( [業態CD] = ? AND [個別店舗用店舗CD] = ? )"
        xSql = xSql & "       )"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngReferGyotaiCode, 4, 0)'業態CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "       [企業CD]"
        xSql = xSql & "     , CASE WHEN [店舗CD] = 0 THEN [個別店舗用店舗CD] ELSE [店舗CD] END"
        xSql = xSql & "     , [ﾒﾆｭｰCD]"
        xSql = xSql & "     , [ﾒﾆｭｰ区分]"
        xSql = xSql & "     , [新旧区分]"
        xSql = xSql & "  ) AS TEMP_履歴_調理工程表_集計情報 "
        xSql = xSql & "    ON TEMP_履歴_調理工程表_集計情報.[企業CD] = WORK.[企業CD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[店舗CD] = WORK.[店舗CD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰ区分] = WORK.[ﾒﾆｭｰ区分] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD] "
        xSql = xSql & "    AND TEMP_履歴_調理工程表_集計情報.[新旧区分] = WORK.[新旧区分] "

        xSql = xSql & "  INNER JOIN [C_履歴_調理工程表] AS TEMP_調理工程表_最新履歴 WITH(NOLOCK)"
        xSql = xSql & "	    ON TEMP_調理工程表_最新履歴.[公開日時] = TEMP_履歴_調理工程表_集計情報.[最終公開日時] "
        xSql = xSql & "     AND ("
        xSql = xSql & "       TEMP_調理工程表_最新履歴.[店舗CD] = WORK.[店舗CD] "
        xSql = xSql & "       OR (TEMP_調理工程表_最新履歴.[業態CD] = WORK.[業態CD] AND TEMP_調理工程表_最新履歴.[個別店舗用店舗CD] = WORK.[店舗CD])"
        xSql = xSql & "     )"
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[企業CD] = TEMP_履歴_調理工程表_集計情報.[企業CD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[ﾒﾆｭｰ区分] = TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰ区分] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[ﾒﾆｭｰCD] = TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰCD] "
        xSql = xSql & "    AND TEMP_調理工程表_最新履歴.[新旧区分] = TEMP_履歴_調理工程表_集計情報.[新旧区分] "
    End Select
    
    '--調理工程表情報（必須）
    xSql = xSql & "      INNER JOIN [C_調理工程表] "
    xSql = xSql & "        ON [C_調理工程表].[調理工程表ID] = TEMP_調理工程表_最新履歴.[調理工程表ID] "
    xSql = xSql & "        AND [C_調理工程表].[公開ステータス] IN (?, ?) "
    Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI, 1, 0)   '公開ステータス:Numeric(1, 0)
    Call xParameterList.AddNumeric(P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST, 1, 0)   '公開ステータス:Numeric(1, 0)


    'WHERE条件
    xSql = xSql & "    WHERE WORK.[SESSIONID] = ? "
    xSql = xSql & "      AND WORK.[作成日時] = ? "
    xSql = xSql & "      AND WORK.[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)

    '--非公開店舗情報（非公開店舗でないこと）
    xSql = xSql & "      AND NOT EXISTS( "
    xSql = xSql & "        SELECT * FROM [C_調理工程表非公開店舗] WITH (NOLOCK) "
    xSql = xSql & "        WHERE [C_調理工程表非公開店舗].[調理工程表ID] = [C_調理工程表].[調理工程表ID] "
    xSql = xSql & "          AND [C_調理工程表非公開店舗].[店舗CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
    xSql = xSql & "      )"

    '最終公開日
    If apdateLatestUpdateDateFrom <> "" Then
        xSql = xSql & " AND TEMP_調理工程表_最新履歴.[公開日時] >= ?"
        Call xParameterList.AddVarchar(apdateLatestUpdateDateFrom & " 00:00:00", 19)      '最終公開日From, varchar(19)
    End If
    If apdateLatestUpdateDateTo <> "" Then
        xTempUpdateDateTo = cfFormatDateYMD(DateAdd("d", 1, apdateLatestUpdateDateTo))
        xSql = xSql & " AND TEMP_調理工程表_最新履歴.[公開日時] < ?"
        Call xParameterList.AddVarchar(xTempUpdateDateTo & " 00:00:00", 19)       '最終公開日To, varchar(19)
    End If    
    
    xSql = xSql & "  ) AS TEMPTABLE "


    xSql = xSql & "WHERE"
    xSql = xSql & "  TEMPTABLE.[SESSIONID] = [WC_調理工程表一覧].[SESSIONID] "
    xSql = xSql & "  AND TEMPTABLE.[作成日時] = [WC_調理工程表一覧].[作成日時] "
    xSql = xSql & "  AND TEMPTABLE.[サーバー名] = [WC_調理工程表一覧].[サーバー名] "
    xSql = xSql & "  AND TEMPTABLE.[企業CD] = [WC_調理工程表一覧].[企業CD] "
    xSql = xSql & "  AND TEMPTABLE.[業態CD] = [WC_調理工程表一覧].[業態CD] "
    xSql = xSql & "  AND TEMPTABLE.[店舗CD] = [WC_調理工程表一覧].[店舗CD] "
    xSql = xSql & "  AND TEMPTABLE.[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
    xSql = xSql & "  AND TEMPTABLE.[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
    xSql = xSql & "  AND TEMPTABLE.[新旧区分] = [WC_調理工程表一覧].[新旧区分]"


    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_ChouriKouteihyoInfo_Tenpo(最新履歴)(kensakuLoad_meisai.asp)")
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

    '2世代目の履歴データの取得
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表一覧] SET"
    xSql = xSql & "  [前回公開日時] = TEMP_履歴_調理工程表_集計情報.[前回公開日時]"

    xSql = xSql & " FROM [WC_調理工程表一覧] "

    '--履歴情報
    xSql = xSql & "  INNER JOIN ( "
    xSql = xSql & "    SELECT [企業CD]"
    xSql = xSql & "      , [業態CD]"
    xSql = xSql & "      , [店舗CD]"
    xSql = xSql & "      , [ﾒﾆｭｰ区分]"
    xSql = xSql & "      , [ﾒﾆｭｰCD]"
    xSql = xSql & "      , [新旧区分]"
    xSql = xSql & "	     , MAX(公開日時) AS 前回公開日時 "
    xSql = xSql & "    FROM [C_履歴_調理工程表] "
    Select Case aplngReferChorikouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN
        '半製品
        xSql = xSql & "  WHERE EXISTS( "
        xSql = xSql & "    SELECT * "
        xSql = xSql & "    FROM ("
        xSql = xSql & "        SELECT"
        xSql = xSql & "          TMP.[調理工程表ID]"
        xSql = xSql & "          , TMP.[公開日時]"
        xSql = xSql & "          , MAX(TMP.[個別店舗用店舗CD]) AS 個別店舗用店舗CD "
        xSql = xSql & "        FROM [C_履歴_調理工程表] AS TMP "
        xSql = xSql & "        WHERE TMP.[企業CD] = ? "
        xSql = xSql & "          AND TMP.[個別店舗用店舗CD] in (0, ?) "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD, Numeric(4, 0)
        '最新データを除いた履歴データで絞込
        xSql = xSql & "          AND EXISTS ("
        xSql = xSql & "             SELECT * FROM [WC_調理工程表一覧] AS WORK WITH(NOLOCK) "
        xSql = xSql & "             WHERE WORK.[SESSIONID] = ?"
        xSql = xSql & "             AND WORK.[作成日時] = ?"
        xSql = xSql & "             AND WORK.[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        xSql = xSql & "             AND TMP.[企業CD] = WORK.[企業CD]"
        xSql = xSql & "             AND TMP.[業態CD] = WORK.[業態CD]"
        xSql = xSql & "             AND TMP.[店舗CD] = WORK.[店舗CD]"
        xSql = xSql & "             AND TMP.[ﾒﾆｭｰ区分] = WORK.[ﾒﾆｭｰ区分]"
        xSql = xSql & "             AND TMP.[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD]"
        xSql = xSql & "             AND TMP.[新旧区分] = WORK.[新旧区分]"
        xSql = xSql & "             AND TMP.[公開日時] < WORK.[最終公開日時]"
        xSql = xSql & "          )"
        xSql = xSql & "        GROUP BY"
        xSql = xSql & "          [調理工程表ID]"
        xSql = xSql & "          , [公開日時]"
        xSql = xSql & "      ) AS TEMP_個別店舗CD取得用工程表履歴 "
        xSql = xSql & "    WHERE TEMP_個別店舗CD取得用工程表履歴.[調理工程表ID] = [C_履歴_調理工程表].[調理工程表ID] "
        xSql = xSql & "      AND TEMP_個別店舗CD取得用工程表履歴.[個別店舗用店舗CD] = [C_履歴_調理工程表].[個別店舗用店舗CD] "
        xSql = xSql & "      AND TEMP_個別店舗CD取得用工程表履歴.[公開日時] = [C_履歴_調理工程表].[公開日時]"
        xSql = xSql & "  ) "
    Case P_CON_CHOURI_KBN_GYOTAI
        '業態
        xSql = xSql & " WHERE [個別店舗用店舗CD] = 0 "
        '最新データを除いた履歴データで絞込
        xSql = xSql & " AND EXISTS ("
        xSql = xSql & "    SELECT * FROM [WC_調理工程表一覧] AS WORK WITH(NOLOCK) "
        xSql = xSql & "    WHERE WORK.[SESSIONID] = ?"
        xSql = xSql & "    AND WORK.[作成日時] = ?"
        xSql = xSql & "    AND WORK.[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        xSql = xSql & "    AND [C_履歴_調理工程表].[企業CD] = WORK.[企業CD]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[業態CD] = WORK.[業態CD]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[店舗CD] = WORK.[店舗CD]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[ﾒﾆｭｰ区分] = WORK.[ﾒﾆｭｰ区分]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[新旧区分] = WORK.[新旧区分]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[公開日時] < WORK.[最終公開日時]"
        xSql = xSql & " )"
    Case P_CON_CHOURI_KBN_TENPO
        '店舗
        xSql = xSql & " WHERE [個別店舗用店舗CD] in (0,?) "
        Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '店舗CD:Numeric(4, 0)
        '最新データを除いた履歴データで絞込
        xSql = xSql & " AND EXISTS ("
        xSql = xSql & "    SELECT * FROM [WC_調理工程表一覧] AS WORK WITH(NOLOCK) "
        xSql = xSql & "    WHERE WORK.[SESSIONID] = ?"
        xSql = xSql & "    AND WORK.[作成日時] = ?"
        xSql = xSql & "    AND WORK.[サーバー名] = ?"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
        xSql = xSql & "    AND [C_履歴_調理工程表].[企業CD] = WORK.[企業CD]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[ﾒﾆｭｰ区分] = WORK.[ﾒﾆｭｰ区分]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD]"
        xSql = xSql & "    AND [C_履歴_調理工程表].[新旧区分] = WORK.[新旧区分]"
        xSql = xSql & "    AND ("
        xSql = xSql & "         [C_履歴_調理工程表].[店舗CD] = WORK.[店舗CD] "
        xSql = xSql & "         OR ([C_履歴_調理工程表].[業態CD] = WORK.[業態CD] AND [C_履歴_調理工程表].[個別店舗用店舗CD] = WORK.[店舗CD])"
        xSql = xSql & "    )"
        xSql = xSql & "    AND [C_履歴_調理工程表].[公開日時] < WORK.[最終公開日時]"
        xSql = xSql & " )"
    End Select
    
    xSql = xSql & "    GROUP BY"
    xSql = xSql & "      [企業CD]"
    xSql = xSql & "      , [業態CD]"
    xSql = xSql & "      , [店舗CD]"
    xSql = xSql & "      , [ﾒﾆｭｰ区分]"
    xSql = xSql & "      , [ﾒﾆｭｰCD]"
    xSql = xSql & "      , [新旧区分]"
    xSql = xSql & "  ) AS TEMP_履歴_調理工程表_集計情報 "
    xSql = xSql & "    ON TEMP_履歴_調理工程表_集計情報.[企業CD] = [WC_調理工程表一覧].[企業CD]"
    If aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_TENPO Then
        xSql = xSql & "	AND ( "
        xSql = xSql & "	 TEMP_履歴_調理工程表_集計情報.[店舗CD] = [WC_調理工程表一覧].[店舗CD]"
        xSql = xSql & "	  OR (TEMP_履歴_調理工程表_集計情報.[業態CD] = [WC_調理工程表一覧].[業態CD] AND TEMP_履歴_調理工程表_集計情報.[店舗CD] = 0)"
        xSql = xSql & "	) "
    Else
        xSql = xSql & "	AND TEMP_履歴_調理工程表_集計情報.[業態CD] = [WC_調理工程表一覧].[業態CD]"
        xSql = xSql & "	AND TEMP_履歴_調理工程表_集計情報.[店舗CD] = [WC_調理工程表一覧].[店舗CD]"
    End If
    xSql = xSql & "	AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分]"
    xSql = xSql & "	AND TEMP_履歴_調理工程表_集計情報.[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD]"
    xSql = xSql & "	AND TEMP_履歴_調理工程表_集計情報.[新旧区分] = [WC_調理工程表一覧].[新旧区分]"


    'WHERE条件
    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND [WC_調理工程表一覧].[表示フラグ] = 1"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_ChouriKouteihyoInfo_Tenpo(2世代目の履歴)(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_ChouriKouteihyoInfo_Tenpo = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function

Function afUpdateWorkNoDispFlg_SearchKeyWord()
'************************************************************************
'*  関数名      : Function afUpdateWorkNoDispFlg_SearchKeyWord
'*  機能概要    : 検索ワードによる絞り込み
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 検索ワードを含まないデータを非表示にする
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTmpArray

    afUpdateWorkNoDispFlg_SearchKeyWord = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表一覧] SET [表示フラグ] = 0"
    xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK)"
    '--全体の注意点の取得
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "      [調理工程表ID]"
    xSql = xSql & "      , [入力値] AS 注意点 "
    xSql = xSql & "    FROM [C_調理工程表詳細] WITH(NOLOCK)"
    xSql = xSql & "    WHERE [表示内容ID] = 'R08_011'"
    xSql = xSql & "  ) AS TMP_注意点 "
    xSql = xSql & "    ON TMP_注意点.[調理工程表ID] = [WC_調理工程表一覧].[調理工程表ID] "
    '一時保存データ
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "      [調理工程表ID]"
    xSql = xSql & "      , [入力値] AS 注意点 "
    xSql = xSql & "    FROM [C_一時保存_調理工程表詳細] WITH(NOLOCK)"
    xSql = xSql & "    WHERE [表示内容ID] = 'R08_011'"
    xSql = xSql & "  ) AS TMP_注意点_一時保存 "
    xSql = xSql & "    ON TMP_注意点_一時保存.[調理工程表ID] = [WC_調理工程表一覧].[調理工程表ID] "
    
    '--備考の取得
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "      [調理工程表ID]"
    xSql = xSql & "      , [入力値] AS 備考 "
    xSql = xSql & "    FROM [C_調理工程表詳細] WITH(NOLOCK)"
    xSql = xSql & "    WHERE [表示内容ID] = 'R08_012'"
    xSql = xSql & "  ) AS TMP_備考 "
    xSql = xSql & "    ON TMP_備考.[調理工程表ID] = [WC_調理工程表一覧].[調理工程表ID] "
    '一時保存データ
    xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "      [調理工程表ID]"
    xSql = xSql & "      , [入力値] AS 備考 "
    xSql = xSql & "    FROM [C_一時保存_調理工程表詳細] WITH(NOLOCK)"
    xSql = xSql & "    WHERE [表示内容ID] = 'R08_012'"
    xSql = xSql & "  ) AS TMP_備考_一時保存 "
    xSql = xSql & "    ON TMP_備考_一時保存.[調理工程表ID] = [WC_調理工程表一覧].[調理工程表ID] "

    'WHERE句
    xSql = xSql & "WHERE [WC_調理工程表一覧].[SESSIONID] = ? "
    xSql = xSql & "  AND [WC_調理工程表一覧].[作成日時] = ? "
    xSql = xSql & "  AND [WC_調理工程表一覧].[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "  AND [WC_調理工程表一覧].[表示フラグ] = 1 "
    xSql = xSql & "  AND [WC_調理工程表一覧].[作成ステータス] <> 0 "

    '検索ワード
    xSql = xSql & "  AND NOT ("
    xTmpArray = Split(apstrSearchKeyWord, ",") 
	For xIdx = 0 To UBound(xTmpArray)
	    If (xIdx <> 0) Then
	        xSql = xSql & cfIIf(aplngKeyWordSearchMethod = P_CON_KEY_WORD_SEARCH_METHOD_AND, " AND"," OR")
	    End If
        xSql = xSql & " ("
        xSql = xSql & "  ISNULL(TMP_注意点.[注意点],'') LIKE ?"
        xSql = xSql & "  OR ISNULL(TMP_注意点_一時保存.[注意点],'') LIKE ?  "
        xSql = xSql & "  OR ISNULL(TMP_備考.[備考],'') LIKE ?  "
        xSql = xSql & "  OR ISNULL(TMP_備考_一時保存.[備考],'') LIKE ?  "
        xSql = xSql & " )"
        Call xParameterList.AddVarchar("%" & xTmpArray(xIdx) & "%" , 102)         '検索ワード
        Call xParameterList.AddVarchar("%" & xTmpArray(xIdx) & "%" , 102)         '検索ワード
        Call xParameterList.AddVarchar("%" & xTmpArray(xIdx) & "%" , 102)         '検索ワード
        Call xParameterList.AddVarchar("%" & xTmpArray(xIdx) & "%" , 102)         '検索ワード
	Next
    xSql = xSql & " )"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkNoDispFlg_SearchKeyWord(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkNoDispFlg_SearchKeyWord = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afInsert_RecipeDLLTargetData(ByRef rblnRecipeDLLExecuteFLg)
'************************************************************************
'*  関数名      : Function afInsert_RecipeDLLTargetData
'*  機能概要    : レシピ展開が必要なデータの確認、[WM_レシピ展開対象]の登録
'*  引数        : ByRef rblnRecipeDLLExecuteFLg：レシピ展開DLL実行ﾌﾗｸﾞ(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ワーク登録件数が0の場合はレシピ展開を行わない
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsert_RecipeDLLTargetData = False
    rblnRecipeDLLExecuteFLg = False

    Set xParameterList = New ParameterList

    'ワークテーブルの事前削除

    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_ﾚｼﾋﾟ展開対象] "
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_RecipeDLLTargetData(kensakuLoad_meisai.asp)")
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

    'レシピ展開が必要なデータを登録
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象] ("
    xSql = xSql & " [SESSIONID] "
    xSql = xSql & ",[作成日時] "
    xSql = xSql & ",[企業CD] "
    xSql = xSql & ",[業態CD] "
    xSql = xSql & ",[店舗CD] "
    xSql = xSql & ",[メニューCD] "
    xSql = xSql & ",[メニュー区分] "
    xSql = xSql & ",[事前登録フラグ] "
    xSql = xSql & ") "
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & " [WC_調理工程表一覧].[SESSIONID] "
    xSql = xSql & ",[WC_調理工程表一覧].[作成日時] "
    xSql = xSql & ",[WC_調理工程表一覧].[企業CD] "
    xSql = xSql & ",[WC_調理工程表一覧].[業態CD] "
    xSql = xSql & ",[WC_調理工程表一覧].[店舗CD] "
    xSql = xSql & ",[WC_調理工程表一覧].[メニューCD] "
    xSql = xSql & ",[WC_調理工程表一覧].[メニュー区分] "
    xSql = xSql & ",1 " '事前登録フラグ
    xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ? "
    xSql = xSql & "   AND [WC_調理工程表一覧].[作成日時] = ? "
    xSql = xSql & "   AND [WC_調理工程表一覧].[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "   AND [WC_調理工程表一覧].[表示フラグ] = 1 "
    
    Select Case aplngReferChorikouteiKubun
    Case P_CON_CHOURI_KBN_HANSEIHIN
        '半製品
        xSql = xSql & "  AND EXISTS( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "      * "
        xSql = xSql & "    FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
        xSql = xSql & "    WHERE [M_ﾚｼﾋﾟ].[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[業態CD] = [WC_調理工程表一覧].[業態CD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[新旧区分] = [WC_調理工程表一覧].[新旧区分]"
        xSql = xSql & "  ) "
        xSql = xSql & "  AND NOT EXISTS( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "      * "
        xSql = xSql & "    FROM [TMP_ﾚｼﾋﾟ展開_半製品] WITH(NOLOCK)"
        xSql = xSql & "    WHERE [TMP_ﾚｼﾋﾟ展開_半製品].[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_半製品].[業態CD] = [WC_調理工程表一覧].[業態CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_半製品].[店舗CD] = [WC_調理工程表一覧].[店舗CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_半製品].[半製品企業食材CD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "  ) "
    Case P_CON_CHOURI_KBN_GYOTAI
        '業態メニュー
        xSql = xSql & "  AND EXISTS( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "      * "
        xSql = xSql & "    FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
        xSql = xSql & "    WHERE [M_ﾚｼﾋﾟ].[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[業態CD] = [WC_調理工程表一覧].[業態CD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[新旧区分] = [WC_調理工程表一覧].[新旧区分]"
        xSql = xSql & "  ) "
        xSql = xSql & "  AND NOT EXISTS( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "      * "
        xSql = xSql & "    FROM [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & "    WHERE [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[業態CD] = [WC_調理工程表一覧].[業態CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[店舗CD] = [WC_調理工程表一覧].[店舗CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "  ) "
    Case P_CON_CHOURI_KBN_TENPO
        '店舗メニュー
        xSql = xSql & "  AND ( "
        xSql = xSql & "   EXISTS( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "      * "
        xSql = xSql & "    FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK) "
        xSql = xSql & "    WHERE"
        xSql = xSql & "      [M_店舗ﾚｼﾋﾟ].[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "      AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = [WC_調理工程表一覧].[店舗CD] "
        xSql = xSql & "      AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
        xSql = xSql & "      AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "      AND [M_店舗ﾚｼﾋﾟ].[新旧区分] = [WC_調理工程表一覧].[新旧区分]"
        xSql = xSql & "   ) "
        xSql = xSql & "   OR EXISTS( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "      * "
        xSql = xSql & "    FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
        xSql = xSql & "    WHERE"
        xSql = xSql & "      [M_ﾚｼﾋﾟ].[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[業態CD] = [WC_調理工程表一覧].[業態CD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[新旧区分] = [WC_調理工程表一覧].[新旧区分]"
        xSql = xSql & "      AND [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 1" '業態・店舗共通
        xSql = xSql & "   ) "
        xSql = xSql & "  ) "
        xSql = xSql & "  AND NOT EXISTS( "
        xSql = xSql & "    SELECT"
        xSql = xSql & "      * "
        xSql = xSql & "    FROM [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ] WITH(NOLOCK)"
        xSql = xSql & "    WHERE [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[企業CD] = [WC_調理工程表一覧].[企業CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[業態CD] = [WC_調理工程表一覧].[業態CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[店舗CD] = [WC_調理工程表一覧].[店舗CD] "
        xSql = xSql & "      AND [TMP_ﾚｼﾋﾟ展開_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
        xSql = xSql & "  ) "
    End Select

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsert_RecipeDLLTargetData(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsert_RecipeDLLTargetData = True
        If xDBResult.RecordCnt > 0 Then
            'ワーク登録件数>0の場合のみレシピ展開を実行する
            rblnRecipeDLLExecuteFLg = True
        End If
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

End Function

Function afExpandRecipe()
'************************************************************************
'*  関数名      : Function afExpandRecipe
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xObjRecipe
    Dim xMessage
    Dim xResult

    afExpandRecipe = False
    aplngResultCode = G_CON_RESULT_CODE_NG

    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Hanseihin Or ExpandRecipe_Menu
    
    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        xMessage = "【CreateObjectエラー】Server.CreateObject(""{P_CON_COM_NAME_RECIPE}"")"
        xMessage = Replace(xMessage, "{P_CON_COM_NAME_RECIPE}", P_CON_COM_NAME_RECIPE)
        Call csWriteErrorLog("afExpandRecipe(kensakuLoad_meisai.asp)", xMessage)
        Exit Function
    End If
    
    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    If err <> 0 Then
        xMessage = "【Initializeエラー】xObjRecipe.Initialize(""{DB_CONNECTSTRING_MSSQL}"")"
        xMessage = Replace(xMessage, "{DB_CONNECTSTRING_MSSQL}", DB_CONNECTSTRING_MSSQL)
        Call csWriteErrorLog("afExpandRecipe(kensakuLoad_meisai.asp)", xMessage)
        Exit Function
    End If
    
    Call xObjRecipe.InitializeLogSetting(Server.MapPath("/errlog/"), agblnDebugMode)
    If err <> 0 Then
        xMessage = "【InitializeLogSettingエラー】xObjRecipe.InitializeLogSetting(""{vLogFolder}"", {vDebugMode})"
        xMessage = Replace(xMessage, "{vLogFolder}", Server.MapPath("/errlog/"))
        xMessage = Replace(xMessage, "{vDebugMode}", agblnDebugMode)
        Call csWriteErrorLog("afExpandRecipe(kensakuLoad_meisai.asp)", xMessage)
        Exit Function
    End If
    
    If aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN Then
        '半製品レシピ展開実行
        xMessage = "xObjRecipe.ExpandRecipe_Hanseihin(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vTenpoCode}, ""{vKigyoShokuzaiCode}"")"
        xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
        xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
        xMessage = Replace(xMessage, "{vKigyoCode}", aplngLogonKigyoCd)
        xMessage = Replace(xMessage, "{vTenpoCode}", "")
        xMessage = Replace(xMessage, "{vKigyoShokuzaiCode}", "")
        Call csWriteDebugLog("afExpandRecipe(kensakuLoad_meisai.asp)", xMessage)
        xResult = xObjRecipe.ExpandRecipe_Hanseihin(Session.SessionID, apstrWorkCreateDate, aplngLogonKigyoCd, "", "")
    Else
        'メニューレシピ展開実行
        xMessage = "xObjRecipe.ExpandRecipe_Menu(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vGyotaiCode}, {vTenpoCode}, ""{vMenuCode}"")"
        xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
        xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
        xMessage = Replace(xMessage, "{vKigyoCode}", aplngLogonKigyoCd)
        xMessage = Replace(xMessage, "{vGyotaiCode}", "")
        xMessage = Replace(xMessage, "{vTenpoCode}", "")
        xMessage = Replace(xMessage, "{vMenuCode}", "")
        Call csWriteDebugLog("afExpandRecipe(pdfAjax.asp)", xMessage)
        xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngLogonKigyoCd, "", "", "")
    End If
    If err <> 0 Or xResult <> 0 Then
        xMessage = "【レシピ展開エラー:" & xResult & "】" & xMessage
        Call csWriteErrorLog("afExpandRecipe(kensakuLoad_meisai.asp)", xMessage)
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    afExpandRecipe = True

End Function

Function afUpdateWorkNoDispFlg_RecipeShokuzaiInfo()
'************************************************************************
'*  関数名      : Function afUpdateWorkNoDispFlg_RecipeShokuzaiInfo
'*  機能概要    : レシピ展開の結果で絞込
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xTmpArray
    Dim xTmpSql

    afUpdateWorkNoDispFlg_RecipeShokuzaiInfo = False

    Set xParameterList = New ParameterList


    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表一覧] SET [表示フラグ] = 0"
    xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK)"
    'WHERE句
    xSql = xSql & "WHERE [WC_調理工程表一覧].[SESSIONID] = ? "
    xSql = xSql & "  AND [WC_調理工程表一覧].[作成日時] = ? "
    xSql = xSql & "  AND [WC_調理工程表一覧].[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "  AND [WC_調理工程表一覧].[表示フラグ] = 1 "

    xSql = xSql & "  AND NOT EXISTS( "
    xSql = xSql & "    SELECT *  FROM [WC_調理工程表一覧] AS WORK WITH(NOLOCK) "
    xSql = xSql & "    WHERE WORK.[SESSIONID] = ? "
    xSql = xSql & "      AND WORK.[作成日時] = ? "
    xSql = xSql & "      AND WORK.[サーバー名] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & "      AND WORK.[表示フラグ] = 1 "
    xSql = xSql & "      AND WORK.[企業CD] = [WC_調理工程表一覧].[企業CD] "
    xSql = xSql & "      AND WORK.[業態CD] = [WC_調理工程表一覧].[業態CD] "
    xSql = xSql & "      AND WORK.[店舗CD] = [WC_調理工程表一覧].[店舗CD] "
    xSql = xSql & "      AND WORK.[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分] "
    xSql = xSql & "      AND WORK.[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD] "
    xSql = xSql & "      AND WORK.[新旧区分] = [WC_調理工程表一覧].[新旧区分] "

    If apblnSearchRecipeShokuzaiCodeFlg Then
        '食材コードの条件が指定されている場合
        xSql = xSql & "      AND ( "
        '--レシピ展開結果情報
        xSql = xSql & "        EXISTS( "
        If aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN Then
            '半製品
            xSql = xSql & "          SELECT * FROM [TMP_レシピ展開_半製品] AS TEMP_レシピ展開情報 WITH (NOLOCK) "
            xSql = xSql & "          WHERE TEMP_レシピ展開情報.[企業CD] = WORK.[企業CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[業態CD] = WORK.[業態CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[店舗CD] = WORK.[店舗CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[半製品企業食材CD] = WORK.[ﾒﾆｭｰCD] "
        Else
            '業態メニュー, 店舗メニュー
            xSql = xSql & "          SELECT * FROM [TMP_レシピ展開_メニュー] AS TEMP_レシピ展開情報 WITH (NOLOCK) "
            xSql = xSql & "          WHERE TEMP_レシピ展開情報.[企業CD] = WORK.[企業CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[業態CD] = WORK.[業態CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[店舗CD] = WORK.[店舗CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[メニューCD] = WORK.[ﾒﾆｭｰCD] "
        End If
        xSql = xSql & "            AND ("
        '食材指定
        If apstrKigyoShokuzaiCode <> "" Then
            xSql = xSql & " TEMP_レシピ展開情報.[企業食材CD] = ? "
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCode, 13)    '食材CD:varchar(13)
        End If
        '食材コード
        Select Case aplngShokuzaiCodeShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_レシピ展開情報.[企業食材CD] = ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)    '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_レシピ展開情報.[企業食材CD] LIKE ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14) '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                If apstrShokuzaiCodeTo <> "" Then
                    xSql = xSql & " ("
                End If
                xSql = xSql & "  TEMP_レシピ展開情報.[企業食材CD] >= ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)    '食材CD:varchar(13)
            End If
            If apstrShokuzaiCodeTo <> "" Then
                If apstrShokuzaiCodeFrom = "" Then
                    If apstrKigyoShokuzaiCode <> "" Then
                        xSql = xSql & " OR"
                    End If
                Else
                    xSql = xSql & " AND"
                End If
                xSql = xSql & " TEMP_レシピ展開情報.[企業食材CD] <= ?"
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " )"
                End If
                Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)    '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrShokuzaiCode <> "" Then
                xTmpArray = Split(apstrShokuzaiCode, vbLf)
                For xIdx = 0 To UBound(xTmpArray)
	                If (xIdx = 0) Then
	                    xTmpSql = "?"
	                Else
	                    xTmpSql = xTmpSql & ",?"
	                End If
	                Call xParameterList.AddVarchar(Trim(xTmpArray(xIdx)), 13)        '食材CD:varchar(13)
	            Next
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_レシピ展開情報.[企業食材CD] IN (" & xTmpSql & ")"
            
            End If
        End Select
        xSql = xSql & "            )"
        xSql = xSql & "        ) "
    
        '--調理工程表登録情報
        xSql = xSql & "        OR EXISTS( "
        xSql = xSql & "          SELECT *  FROM ( "
        xSql = xSql & "              SELECT"
        xSql = xSql & "                [調理工程表ID]"
        xSql = xSql & "                , [入力値] AS 企業食材CD "
        xSql = xSql & "              FROM [C_調理工程表詳細] WITH (NOLOCK) "
        xSql = xSql & "              WHERE [企業CD] = ? "
        xSql = xSql & "                AND [表示内容ID] = 'R06_010'"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        xSql = xSql & "            ) AS TEMP_調理工程表_企業食材CD "
        xSql = xSql & "          WHERE TEMP_調理工程表_企業食材CD.[調理工程表ID] = WORK.[調理工程表ID] "
        xSql = xSql & "            AND ("
        '食材指定
        If apstrKigyoShokuzaiCode <> "" Then
            xSql = xSql & " TEMP_調理工程表_企業食材CD.[企業食材CD] = ? "
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCode, 13)    '食材CD:varchar(13)
        End If
        '食材コード
        Select Case aplngShokuzaiCodeShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_調理工程表_企業食材CD.[企業食材CD] = ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)    '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_調理工程表_企業食材CD.[企業食材CD] LIKE ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14) '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                If apstrShokuzaiCodeTo <> "" Then
                    xSql = xSql & " ("
                End If
                xSql = xSql & "  TEMP_調理工程表_企業食材CD.[企業食材CD] >= ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)    '食材CD:varchar(13)
            End If
            If apstrShokuzaiCodeTo <> "" Then
                If apstrShokuzaiCodeFrom = "" Then
                    If apstrKigyoShokuzaiCode <> "" Then
                        xSql = xSql & " OR"
                    End If
                Else
                    xSql = xSql & " AND"
                End If
                xSql = xSql & " TEMP_調理工程表_企業食材CD.[企業食材CD] <= ?"
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " )"
                End If
                Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)    '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrShokuzaiCode <> "" Then
                xTmpArray = Split(apstrShokuzaiCode, vbLf)
                For xIdx = 0 To UBound(xTmpArray)
	                If (xIdx = 0) Then
	                    xTmpSql = "?"
	                Else
	                    xTmpSql = xTmpSql & ",?"
	                End If
	                Call xParameterList.AddVarchar(Trim(xTmpArray(xIdx)), 13)        '食材CD:varchar(13)
	            Next
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_調理工程表_企業食材CD.[企業食材CD] IN (" & xTmpSql & ")"
            
            End If
        End Select
        xSql = xSql & "            )"
        xSql = xSql & "        )"
    
        '--調理工程表（一時保存）登録情報
        xSql = xSql & "        OR EXISTS( "
        xSql = xSql & "          SELECT *  FROM ( "
        xSql = xSql & "              SELECT"
        xSql = xSql & "                [調理工程表ID]"
        xSql = xSql & "                , [入力値] AS 企業食材CD "
        xSql = xSql & "              FROM [C_一時保存_調理工程表詳細] WITH (NOLOCK) "
        xSql = xSql & "              WHERE [企業CD] = ? "
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        xSql = xSql & "                AND [表示内容ID] = 'R06_010'"
        xSql = xSql & "            ) AS TEMP_一時保存_調理工程表_企業食材CD "
        xSql = xSql & "          WHERE"
        xSql = xSql & "            TEMP_一時保存_調理工程表_企業食材CD.[調理工程表ID] = WORK.[調理工程表ID] "
        xSql = xSql & "            AND ("
        '食材指定
        If apstrKigyoShokuzaiCode <> "" Then
            xSql = xSql & " TEMP_一時保存_調理工程表_企業食材CD.[企業食材CD] = ? "
            Call xParameterList.AddVarchar(apstrKigyoShokuzaiCode, 13)    '食材CD:varchar(13)
        End If
        '食材コード
        Select Case aplngShokuzaiCodeShiteiMethod
        Case G_CON_SHITEI_METHOD_VALUE
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_一時保存_調理工程表_企業食材CD.[企業食材CD] = ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)    '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_PREFIX_SEARCH
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_一時保存_調理工程表_企業食材CD.[企業食材CD] LIKE ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom & "%", 14) '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_RANGE
            If apstrShokuzaiCodeFrom <> "" Then
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                If apstrShokuzaiCodeTo <> "" Then
                    xSql = xSql & " ("
                End If
                xSql = xSql & "  TEMP_一時保存_調理工程表_企業食材CD.[企業食材CD] >= ?"
                Call xParameterList.AddVarchar(apstrShokuzaiCodeFrom, 13)    '食材CD:varchar(13)
            End If
            If apstrShokuzaiCodeTo <> "" Then
                If apstrShokuzaiCodeFrom = "" Then
                    If apstrKigyoShokuzaiCode <> "" Then
                        xSql = xSql & " OR"
                    End If
                Else
                    xSql = xSql & " AND"
                End If
                xSql = xSql & " TEMP_一時保存_調理工程表_企業食材CD.[企業食材CD] <= ?"
                If apstrShokuzaiCodeFrom <> "" Then
                    xSql = xSql & " )"
                End If
                Call xParameterList.AddVarchar(apstrShokuzaiCodeTo, 13)    '食材CD:varchar(13)
            End If
        Case G_CON_SHITEI_METHOD_MULTIPLE
            If apstrShokuzaiCode <> "" Then
                xTmpArray = Split(apstrShokuzaiCode, vbLf)
                For xIdx = 0 To UBound(xTmpArray)
	                If (xIdx = 0) Then
	                    xTmpSql = "?"
	                Else
	                    xTmpSql = xTmpSql & ",?"
	                End If
	                Call xParameterList.AddVarchar(Trim(xTmpArray(xIdx)), 13)        '食材CD:varchar(13)
	            Next
                If apstrKigyoShokuzaiCode <> "" Then
                    xSql = xSql & " OR"
                End If
                xSql = xSql & " TEMP_一時保存_調理工程表_企業食材CD.[企業食材CD] IN (" & xTmpSql & ")"
            
            End If
        End Select
        xSql = xSql & "            )"
        xSql = xSql & "        )"

        xSql = xSql & "   ) "
    End If
    If apblnSearchRecipeShokuzaiNameFlg Then
        '食材名称の条件が指定されている場合
        xSql = xSql & "      AND ( "
        '--レシピ展開結果情報
        xSql = xSql & "        EXISTS( "
        If aplngReferChorikouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN Then
            '半製品
            xSql = xSql & "          SELECT * FROM [TMP_レシピ展開_半製品] AS TEMP_レシピ展開情報 WITH (NOLOCK) "
            xSql = xSql & "		        INNER JOIN [M_企業食材] WITH(NOLOCK)"
            xSql = xSql & "		        ON [M_企業食材].[企業CD] = TEMP_レシピ展開情報.[企業CD]"
            xSql = xSql & "		        AND [M_企業食材].[企業食材CD] = TEMP_レシピ展開情報.[企業食材CD]"
            xSql = xSql & "          WHERE TEMP_レシピ展開情報.[企業CD] = WORK.[企業CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[業態CD] = WORK.[業態CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[店舗CD] = WORK.[店舗CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[半製品企業食材CD] = WORK.[ﾒﾆｭｰCD] "
        Else
            '業態メニュー, 店舗メニュー
            xSql = xSql & "          SELECT * FROM [TMP_レシピ展開_メニュー] AS TEMP_レシピ展開情報 WITH (NOLOCK) "
            xSql = xSql & "		        INNER JOIN [M_企業食材] WITH(NOLOCK)"
            xSql = xSql & "		        ON [M_企業食材].[企業CD] = TEMP_レシピ展開情報.[企業CD]"
            xSql = xSql & "		        AND [M_企業食材].[企業食材CD] = TEMP_レシピ展開情報.[企業食材CD]"
            xSql = xSql & "          WHERE TEMP_レシピ展開情報.[企業CD] = WORK.[企業CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[業態CD] = WORK.[業態CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[店舗CD] = WORK.[店舗CD] "
            xSql = xSql & "            AND TEMP_レシピ展開情報.[メニューCD] = WORK.[ﾒﾆｭｰCD] "
        End If
        '食材名称
        xSql = xSql & "            AND [M_企業食材].[企業食材名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)  '食材名称, varchar(50)
        xSql = xSql & "        )"
        
        '--レシピ直接入力情報
        xSql = xSql & "        OR EXISTS( "
        xSql = xSql & "          SELECT *  FROM [M_ﾚｼﾋﾟ食材_直接入力用] WITH (NOLOCK) "
        xSql = xSql & "          WHERE [M_ﾚｼﾋﾟ食材_直接入力用].[企業CD] = WORK.[企業CD] "
        If aplngReferChorikouteiKubun <> P_CON_CHOURI_KBN_TENPO Then
            xSql = xSql & "            AND [M_ﾚｼﾋﾟ食材_直接入力用].[業態CD] = WORK.[業態CD] "
        End If
        xSql = xSql & "            AND [M_ﾚｼﾋﾟ食材_直接入力用].[店舗CD] = WORK.[店舗CD] "
        xSql = xSql & "            AND [M_ﾚｼﾋﾟ食材_直接入力用].[ﾒﾆｭｰ区分] = WORK.[ﾒﾆｭｰ区分] "
        xSql = xSql & "            AND [M_ﾚｼﾋﾟ食材_直接入力用].[ﾒﾆｭｰCD] = WORK.[ﾒﾆｭｰCD] "
        xSql = xSql & "            AND [M_ﾚｼﾋﾟ食材_直接入力用].[新旧区分] = WORK.[新旧区分]"
        '食材名称
        xSql = xSql & "			   AND [M_ﾚｼﾋﾟ食材_直接入力用].[食材名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)  '食材名称, varchar(50)
        xSql = xSql & "        )"
        

        '--調理工程表登録情報
        xSql = xSql & "        OR EXISTS( "
        xSql = xSql & "          SELECT *  FROM ( "
        xSql = xSql & "              SELECT"
        xSql = xSql & "                [調理工程表ID]"
        xSql = xSql & "                , [入力値] AS 企業食材名称 "
        xSql = xSql & "              FROM [C_調理工程表詳細] WITH (NOLOCK) "
        xSql = xSql & "              WHERE [企業CD] = ? "
        xSql = xSql & "                AND [表示内容ID] = 'R06_020'"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        xSql = xSql & "            ) AS TEMP_調理工程表_企業食材名称 "
        xSql = xSql & "          WHERE TEMP_調理工程表_企業食材名称.[調理工程表ID] = WORK.[調理工程表ID] "
        '食材名称
        xSql = xSql & "            AND TEMP_調理工程表_企業食材名称.[企業食材名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)  '食材名称, varchar(50)
        xSql = xSql & "        )"

        '--調理工程表（一時保存）登録情報
        xSql = xSql & "        OR EXISTS( "
        xSql = xSql & "          SELECT *  FROM ( "
        xSql = xSql & "              SELECT"
        xSql = xSql & "                [調理工程表ID]"
        xSql = xSql & "                , [入力値] AS 企業食材名称 "
        xSql = xSql & "              FROM [C_一時保存_調理工程表詳細] WITH (NOLOCK) "
        xSql = xSql & "              WHERE [企業CD] = ? "
        xSql = xSql & "                AND [表示内容ID] = 'R06_020'"
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   '企業CD:Numeric(8, 0)
        xSql = xSql & "            ) AS TEMP_一時保存_調理工程表_企業食材名称 "
        xSql = xSql & "          WHERE TEMP_一時保存_調理工程表_企業食材名称.[調理工程表ID] = WORK.[調理工程表ID] "
        '食材名称
        xSql = xSql & "            AND TEMP_一時保存_調理工程表_企業食材名称.[企業食材名称] LIKE ?"
        Call xParameterList.AddVarchar("%" & apstrShokuzaiName & "%", 52)  '食材名称, varchar(50)
        xSql = xSql & "        )"
        xSql = xSql & "   ) "
    End If
    xSql = xSql & "  )"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkNoDispFlg_RecipeShokuzaiInfo(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkNoDispFlg_RecipeShokuzaiInfo = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afCreateSubQuery_VM_NewOldHanseihin()
'************************************************************************
'*  関数名      : Function afCreateSubQuery_VM_NewOldHanseihin
'*  機能概要    : 新旧半製品情報を取得するｻﾌﾞｸｴﾘを生成
'*  引数        : 無し
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "      [企業CD]"
    xSql = xSql & "     ,0 AS 業態CD "
    xSql = xSql & "     ,0 AS 店舗CD"
    xSql = xSql & "     ,'' AS 業態店舗名称"
    xSql = xSql & "     ,[企業食材CD] AS ﾒﾆｭｰCD"
    xSql = xSql & "     ,ISNULL([企業食材名称], '') AS ﾒﾆｭｰ名称"
    xSql = xSql & "     ,[大分類CD]"
    xSql = xSql & "     ,[中分類CD]"
    xSql = xSql & "     ,[原価]"
    xSql = xSql & "     ,[開始日]"
    xSql = xSql & "     ,[終了日]"
    xSql = xSql & "     ,[新旧区分]"
    xSql = xSql & "     ,1 AS ﾒﾆｭｰ区分"
    '--FROM句
    xSql = xSql & " FROM ("
    '--旧半製品
    xSql = xSql & "     SELECT"
    xSql = xSql & "          [M_企業食材].[企業CD]"
    xSql = xSql & "         ,[M_企業食材].[企業食材CD]"
    xSql = xSql & "         ,[M_企業食材].[企業食材名称]"
    xSql = xSql & "         ,[M_企業食材].[大分類CD]"
    xSql = xSql & "         ,[M_企業食材].[中分類CD]"
    xSql = xSql & "         ,[M_企業食材].[半製品原価] AS 原価"
    xSql = xSql & "         ,[M_企業食材].[半製品取扱開始日] AS 開始日"
    xSql = xSql & "         ,CASE WHEN [M_企業食材].[新半製品開始日]<>'9999/99/99' "
    xSql = xSql & "          THEN CONVERT(VARCHAR,DATEADD(d,-1,[M_企業食材].[新半製品開始日]),111) "
    xSql = xSql & "          ELSE [M_企業食材].[半製品取扱終了日] "
    xSql = xSql & "          END AS 終了日"
    xSql = xSql & "         ,0 AS 新旧区分"
    xSql = xSql & "     FROM [M_企業食材]	WITH(NOLOCK)"
    xSql = xSql & "     WHERE [M_企業食材].[半製品区分] = 1"
    xSql = xSql & "       AND [M_企業食材].[ロス管理対象区分] <> 0"
    '--新半製品
    xSql = xSql & "     UNION ALL"
    xSql = xSql & "     SELECT"
    xSql = xSql & "          [M_企業食材].[企業CD]"
    xSql = xSql & "         ,[M_企業食材].[企業食材CD]"
    xSql = xSql & "         ,[M_企業食材].[企業食材名称]"
    xSql = xSql & "         ,[M_企業食材].[大分類CD]"
    xSql = xSql & "         ,[M_企業食材].[中分類CD]"
    xSql = xSql & "         ,[M_企業食材].[新半製品原価] AS 原価"
    xSql = xSql & "         ,[M_企業食材].[新半製品開始日] AS 開始日"
    xSql = xSql & "         ,[M_企業食材].[半製品取扱終了日] AS 終了日"
    xSql = xSql & "         ,2 AS 新旧区分"
    xSql = xSql & "     FROM [M_企業食材]	WITH(NOLOCK)"
    xSql = xSql & "     WHERE [M_企業食材].[半製品区分] = 1"
    xSql = xSql & "       AND [M_企業食材].[ロス管理対象区分] <> 0"
    xSql = xSql & "           AND [M_企業食材].[新半製品開始日] <> '9999/99/99'"
    xSql = xSql & " ) 半製品食材"


    afCreateSubQuery_VM_NewOldHanseihin = xSql

End Function

Function afCreateSubQuery_VM_NewOldGyotaiMenu()
'************************************************************************
'*  関数名      : Function afCreateSubQuery_VM_NewOldGyotaiMenu
'*  機能概要    : 新旧業態ﾒﾆｭｰ情報を取得するｻﾌﾞｸｴﾘを生成
'*  引数        : 無し
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   業態ﾒﾆｭｰ.[企業CD]"
    xSql = xSql & "   , 業態ﾒﾆｭｰ.[業態CD]"
    xSql = xSql & "   , 0 AS [店舗CD]"
    xSql = xSql & "   , [M_業態].[業態名称] AS 業態店舗名称"
    xSql = xSql & "   , [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "   , M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.[ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]"
    xSql = xSql & "   , 業態ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "   , ISNULL([M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称], '') AS ﾒﾆｭｰ部門名称"
    xSql = xSql & "   , [ﾒﾆｭｰCD]"
    xSql = xSql & "   , ISNULL([ﾒﾆｭｰ名称], '') AS ﾒﾆｭｰ名称"
    xSql = xSql & "   , [売価]"
    xSql = xSql & "   , [原価]"
    xSql = xSql & "   , [ﾒﾆｭｰ開始日] AS 開始日"
    xSql = xSql & "   , [ﾒﾆｭｰ終了日] AS 終了日"
    xSql = xSql & "   , [新旧区分]"
    xSql = xSql & "   , 0 AS ﾒﾆｭｰ区分"
    '--FROM句
    xSql = xSql & " FROM ( "
    '--旧メニュー
    xSql = xSql & "     SELECT"
    xSql = xSql & "       [M_ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[業態CD]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[ﾒﾆｭｰ名称]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[売価]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[原価]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[予約日] AS ﾒﾆｭｰ開始日"
    xSql = xSql & "       , CASE WHEN [M_ﾒﾆｭｰ].[新予約日] <> '9999/99/99' "
    xSql = xSql & "         THEN CONVERT(VARCHAR, DATEADD(d, - 1, [M_ﾒﾆｭｰ].[新予約日]), 111) "
    xSql = xSql & "         ELSE [M_ﾒﾆｭｰ].[終了日]"
    xSql = xSql & "         END AS ﾒﾆｭｰ終了日"
    xSql = xSql & "       , 0 AS 新旧区分 "
    xSql = xSql & "     FROM [M_ﾒﾆｭｰ] WITH (NOLOCK)                        "
    '--新メニュー
    xSql = xSql & "     UNION ALL "
    xSql = xSql & "     SELECT"
    xSql = xSql & "       [M_ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[業態CD]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[新ﾒﾆｭｰ部門CD] AS ﾒﾆｭｰ部門CD"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] AS ﾒﾆｭｰ名称"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[新売価] AS 売価"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[新原価] AS 原価"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[新予約日] AS ﾒﾆｭｰ開始日"
    xSql = xSql & "       , [M_ﾒﾆｭｰ].[終了日] AS ﾒﾆｭｰ終了日"
    xSql = xSql & "       , 2 新旧区分 "
    xSql = xSql & "     FROM [M_ﾒﾆｭｰ] WITH (NOLOCK) "
    xSql = xSql & "     WHERE [M_ﾒﾆｭｰ].[新予約日] <> '9999/99/99'"
    xSql = xSql & "   ) AS 業態ﾒﾆｭｰ                                      "
    '--JOIN句
    xSql = xSql & "   LEFT JOIN [M_ﾒﾆｭｰ部門] WITH (NOLOCK) "
    xSql = xSql & "     ON 業態ﾒﾆｭｰ.[企業CD] = [M_ﾒﾆｭｰ部門].[企業CD] "
    xSql = xSql & "     AND 業態ﾒﾆｭｰ.[業態CD] = [M_ﾒﾆｭｰ部門].[業態CD] "
    xSql = xSql & "     AND 業態ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD] = [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] "
    xSql = xSql & "   LEFT JOIN [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WITH (NOLOCK) "
    xSql = xSql & "     ON [M_ﾒﾆｭｰ部門].[企業CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD] "
    xSql = xSql & "     AND [M_ﾒﾆｭｰ部門].[業態CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD] "
    xSql = xSql & "     AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] "
    xSql = xSql & "   INNER JOIN [M_業態] WITH (NOLOCK) "
    xSql = xSql & "     ON 業態ﾒﾆｭｰ.[企業CD] = [M_業態].[企業CD] "
    xSql = xSql & "     AND 業態ﾒﾆｭｰ.[業態CD] = [M_業態].[業態CD]"

    afCreateSubQuery_VM_NewOldGyotaiMenu = xSql

End Function

Function afCreateSubQuery_VM_NewOldTenpoMenu()
'************************************************************************
'*  関数名      : Function afCreateSubQuery_VM_NewOldTenpoMenu
'*  機能概要    : 新旧店舗ﾒﾆｭｰ情報を取得するｻﾌﾞｸｴﾘを生成
'*  引数        : 無し
'*  戻り値      : SQL
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql

    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "      店舗ﾒﾆｭｰ.[企業CD]"
    xSql = xSql & "     ,店舗ﾒﾆｭｰ.[店舗CD]"
    xSql = xSql & "     ,[M_店舗].[店舗名称] AS 業態店舗名称"
    xSql = xSql & "     ,[M_店舗].[業態CD]"
    xSql = xSql & "     ,[M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
    xSql = xSql & "     ,[M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称]"
    xSql = xSql & "     ,店舗ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "     ,ISNULL([M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門名称], '') AS ﾒﾆｭｰ部門名称"
    xSql = xSql & "     ,[ﾒﾆｭｰCD]"
    xSql = xSql & "     ,ISNULL([ﾒﾆｭｰ名称], '') AS ﾒﾆｭｰ名称"
    xSql = xSql & "     ,[売価]"
    xSql = xSql & "     ,[原価]"
    xSql = xSql & "     ,[ﾒﾆｭｰ開始日] AS 開始日"
    xSql = xSql & "     ,[ﾒﾆｭｰ終了日] AS 終了日"
    xSql = xSql & "     ,[新旧区分]"
    xSql = xSql & "     ,0 AS ﾒﾆｭｰ区分"
    '--FROM句
    xSql = xSql & " FROM ("
    '--旧メニュー
    xSql = xSql & "     SELECT"
    xSql = xSql & "          [M_店舗ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰ名称]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[売価]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[原価]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[予約日] AS ﾒﾆｭｰ開始日"
    xSql = xSql & "         ,CASE WHEN [M_店舗ﾒﾆｭｰ].[新予約日]<>'9999/99/99'"
    xSql = xSql & "          THEN CONVERT(VARCHAR,DATEADD(d,-1,M_店舗ﾒﾆｭｰ.新予約日),111) "
    xSql = xSql & "          ELSE M_店舗ﾒﾆｭｰ.終了日 "
    xSql = xSql & "          END  AS ﾒﾆｭｰ終了日"
    xSql = xSql & "         ,0 AS 新旧区分"
    xSql = xSql & "     FROM [M_店舗ﾒﾆｭｰ]	WITH(NOLOCK)"
    '--新メニュー
    xSql = xSql & "     UNION ALL"
    xSql = xSql & "     SELECT"
    xSql = xSql & "          [M_店舗ﾒﾆｭｰ].[企業CD]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[店舗CD]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[新ﾒﾆｭｰ部門CD] AS ﾒﾆｭｰ部門CD"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[新ﾒﾆｭｰ名称] AS ﾒﾆｭｰ名称"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[新売価] AS 売価"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[新原価] AS 原価"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[新予約日] AS ﾒﾆｭｰ開始日"
    xSql = xSql & "         ,[M_店舗ﾒﾆｭｰ].[終了日] AS ﾒﾆｭｰ終了日"
    xSql = xSql & "         ,2 AS 新旧区分"
    xSql = xSql & "     FROM [M_店舗ﾒﾆｭｰ]	WITH(NOLOCK)"
    xSql = xSql & "     WHERE [M_店舗ﾒﾆｭｰ].[新予約日]<>'9999/99/99'"
    xSql = xSql & " ) 店舗ﾒﾆｭｰ"
    '--JOIN句
    xSql = xSql & " INNER JOIN [M_店舗]	WITH(NOLOCK)"
    xSql = xSql & "   ON 店舗ﾒﾆｭｰ.[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & "  AND 店舗ﾒﾆｭｰ.[店舗CD] = [M_店舗].[店舗CD]"
    xSql = xSql & " LEFT JOIN [M_店舗ﾒﾆｭｰ部門]	WITH(NOLOCK)"
    xSql = xSql & "   ON 店舗ﾒﾆｭｰ.[企業CD] = [M_店舗ﾒﾆｭｰ部門].[企業CD]"
    xSql = xSql & "  AND 店舗ﾒﾆｭｰ.[店舗CD] = [M_店舗ﾒﾆｭｰ部門].[店舗CD]"
    xSql = xSql & "  AND 店舗ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD] = [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD]"
    xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ]	WITH(NOLOCK)"
    xSql = xSql & "   ON [M_店舗ﾒﾆｭｰ部門].[企業CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[企業CD]"
    xSql = xSql & "  AND [M_店舗].[業態CD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[業態CD]"
    xSql = xSql & "  AND [M_店舗ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] = [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"

    afCreateSubQuery_VM_NewOldTenpoMenu = xSql

End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 画面指定に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWork_RowNumber = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [WC_調理工程表一覧] SET"
    xSql = xSql & " [行番号] = TMP.行番号"
    xSql = xSql & " FROM"
    xSql = xSql & "(SELECT"
    xSql = xSql & " [WC_調理工程表一覧].[SESSIONID]"
    xSql = xSql & ",[WC_調理工程表一覧].[作成日時]"
    xSql = xSql & ",[WC_調理工程表一覧].[サーバー名]"
    xSql = xSql & ",[WC_調理工程表一覧].[企業CD]"
    xSql = xSql & ",[WC_調理工程表一覧].[業態CD]"
    xSql = xSql & ",[WC_調理工程表一覧].[店舗CD]"
    xSql = xSql & ",[WC_調理工程表一覧].[ﾒﾆｭｰ区分]"
    xSql = xSql & ",[WC_調理工程表一覧].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[WC_調理工程表一覧].[新旧区分]"
    xSql = xSql & ",ROW_NUMBER() OVER "
    xSql = xSql & "(ORDER BY"
    If Not apblnIsTenpo And aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then
        '本部ログイン・「店舗メニュー」検索時は店舗CD順に表示
        xSql = xSql & " [WC_調理工程表一覧].[店舗CD]"
    Else
        xSql = xSql & " [WC_調理工程表一覧].[業態CD]"
        xSql = xSql & ",[WC_調理工程表一覧].[店舗CD]"
    End If
    xSql = xSql & ",[WC_調理工程表一覧].[ﾒﾆｭｰCD]"
    xSql = xSql & ",[WC_調理工程表一覧].[新旧区分]"
    xSql = xSql & ") AS 行番号"
    xSql = xSql & " FROM [WC_調理工程表一覧]"
    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    xSql = xSql & " AND [WC_調理工程表一覧].[表示フラグ] = 1"
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE TMP.[SESSIONID] = [WC_調理工程表一覧].[SESSIONID]"
    xSql = xSql & " AND TMP.[作成日時] = [WC_調理工程表一覧].[作成日時]"
    xSql = xSql & " AND TMP.[サーバー名] = [WC_調理工程表一覧].[サーバー名]"
    xSql = xSql & " AND TMP.[企業CD] = [WC_調理工程表一覧].[企業CD]"
    xSql = xSql & " AND TMP.[業態CD] = [WC_調理工程表一覧].[業態CD]"
    xSql = xSql & " AND TMP.[店舗CD] = [WC_調理工程表一覧].[店舗CD]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰ区分] = [WC_調理工程表一覧].[ﾒﾆｭｰ区分]"
    xSql = xSql & " AND TMP.[ﾒﾆｭｰCD] = [WC_調理工程表一覧].[ﾒﾆｭｰCD]"
    xSql = xSql & " AND TMP.[新旧区分] = [WC_調理工程表一覧].[新旧区分]"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_RowNumber(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_RowNumber = True
    Case Else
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
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xlngRecordFrom              '検索行番号開始
    Dim xlngRecordTo                '検索行番号開始
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False

    xlngRecordFrom = aplngDisplayCount * (aplngCurrentPage - 1) + 1
    xlngRecordTo   = aplngDisplayCount * aplngCurrentPage

    Set xParameterList = New ParameterList
    'SQL文(件数取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[表示フラグ] = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    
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

    Set xParameterList = New ParameterList
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "  [業態CD]"
    xSql = xSql & " ,[店舗CD]"
    xSql = xSql & " ,[業態店舗名称]"
    xSql = xSql & " ,[ﾒﾆｭｰ区分]"
    xSql = xSql & " ,[ﾒﾆｭｰCD]"
    xSql = xSql & " ,[ﾒﾆｭｰ名称]"
    xSql = xSql & " ,[新旧区分]"
    xSql = xSql & " ,[開始日]"
    xSql = xSql & " ,[業態ﾒﾆｭｰ用調理工程表存在区分]"
    xSql = xSql & " ,[作成ステータス]"
    xSql = xSql & " ,[調理工程表ID]"
    xSql = xSql & " ,[調理工程区分]"
    xSql = xSql & " ,[選択レイアウトCD]"
    xSql = xSql & " ,[選択レイアウト名称]"
    xSql = xSql & " ,[公開ステータス]"
    xSql = xSql & " ,[非公開店舗存在区分]"
    xSql = xSql & " ,[最新調理工程表履歴ID]"
    xSql = xSql & " ,[履歴数]"
    xSql = xSql & " ,[調理工程表更新日時]"
    xSql = xSql & " ,[最終公開日時]"
    xSql = xSql & " ,[前回公開日時]"
    xSql = xSql & " FROM [WC_調理工程表一覧] WITH(NOLOCK)"
    xSql = xSql & " WHERE [WC_調理工程表一覧].[SESSIONID] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[作成日時] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[サーバー名] = ?"
    xSql = xSql & " AND [WC_調理工程表一覧].[表示フラグ] = 1"
    xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
    xSql = xSql & " ORDER BY [行番号]"

    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)         'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(xlngRecordFrom, 5, 0)        '行番号, numeric(5, 0)
    Call xParameterList.AddNumeric(xlngRecordTo, 5, 0)          '行番号, numeric(5, 0)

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


Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    If apstrSourceId = "" Then
        '検索ボタン押下時
%>
<div id="divResult_MeisaiSearch">
<% Call asCreateHtml_MeisaiSearch_Result() %>
</div>
<%
        '■ボタン説明レイヤ
        asCreateHtml_ButtonDescriptionLayer()
    Else
        'ページ遷移時
        Call asCreateHtml_MeisaiSearch_Result()
    End If
End Sub

Sub asCreateHtml_MeisaiSearch_Result()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Result()
'*  機能概要    : 検索処理結果HTMLを出力する(検索条件部以外)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xIdx
    Dim xTempSubHeaderKeyCode    'ﾒﾆｭｰ検索時のサブヘッダ表示判断用
    Dim xPrevSubHeaderKeyCode    'ﾒﾆｭｰ検索時のサブヘッダ表示判断用
    Dim xColspan
    Dim xMaxPage                '総ページ数
    Dim xTempAdjustWidth        'ﾍﾟｰｼﾞ内複数選択処理ボタン部の表示位置調整用

    '変数初期化
    xTempSubHeaderKeyCode = 0
    xPrevSubHeaderKeyCode = 0

    ' 総ページ数
    xMaxPage = (aplngDataCount + aplngDisplayCount - 1) \ aplngDisplayCount

    '表示位置調整用
    xTempAdjustWidth = "540px"

    '■ページボタン部 と ページ内複数選択処理ボタン部出力（明細上部）
    Call asCreateHtml_MeisaiButtonBlock(xMaxPage, "")
    
    If apMeisaiDBResult.RecordCnt > 0 Then
        '◆明細固定列を出力（※明細固定列は実際の明細の上に２列だけの同内容をレイヤとして重ねている）
%>
<div id="divMaskLeft_MeisaiSearch" style="width:10px;position:absolute;background-color:white;z-index:9">
    <table id="tblMaskLeft_MeisaiSearch" class="tbl_radius tbl_shadow tbl_border" style="margin-left: 10px;">
    <%
        Call asCreateHtml_MeisaiSearch_TableHeader(True)
        For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
            '・サブヘッダの出力
            xColspan = 2
            Select Case aplngChouriKouteiKubun
            Case P_CON_CHOURI_KBN_GYOTAI
                '業態メニュー
                xTempSubHeaderKeyCode = cfTryCLng(apMeisaiDBResult.RecordTbl(0, xIdx),0)
                If xTempSubHeaderKeyCode <> xPrevSubHeaderKeyCode Then
                    'ｷｰﾌﾞﾚｲｸ時にサブヘッダを出力
                    Call asCreateHtml_MeisaiSearch_TableSubHeader(xTempSubHeaderKeyCode, xColspan, xIdx)
                    xPrevSubHeaderKeyCode = xTempSubHeaderKeyCode
                End If
            Case P_CON_CHOURI_KBN_TENPO
                '店舗メニュー/メニュー（店舗ログイン時）
                xTempSubHeaderKeyCode = cfTryCLng(apMeisaiDBResult.RecordTbl(1, xIdx),0)
                If Not apblnIsTenpo And xTempSubHeaderKeyCode <> xPrevSubHeaderKeyCode Then
                    'ｷｰﾌﾞﾚｲｸ時にサブヘッダを出力（本部ログイン時のみ）
                    Call asCreateHtml_MeisaiSearch_TableSubHeader(xTempSubHeaderKeyCode, xColspan, xIdx)
                    xPrevSubHeaderKeyCode = xTempSubHeaderKeyCode
                End If
            Case Else
                '半製品の時はサブヘッダの出力は無し
            End Select
            
            '・明細の出力
            Call asCreateHtml_MeisaiSearch_TableField_MaskLeft(xIdx)
        Next
        xTempSubHeaderKeyCode = 0
        xPrevSubHeaderKeyCode = 0
    %>
    </table>
</div>
<%  End If %>
<table id="tblResult_MeisaiSearch" class="tbl_radius tbl_shadow tbl_border" style="margin-top:5px;margin-bottom:5px;">
<%
Call asCreateHtml_MeisaiSearch_TableHeader(False)
If apMeisaiDBResult.RecordCnt > 0 Then
    For xIdx = 0 To apMeisaiDBResult.RecordCnt - 1
        
        '■サブヘッダの出力
        Select Case aplngChouriKouteiKubun
        Case P_CON_CHOURI_KBN_GYOTAI
            '業態メニュー
            xColspan = 15
            xTempSubHeaderKeyCode = cfTryCLng(apMeisaiDBResult.RecordTbl(0, xIdx),0)
            If xTempSubHeaderKeyCode <> xPrevSubHeaderKeyCode Then
                'ｷｰﾌﾞﾚｲｸ時にサブヘッダを出力
                Call asCreateHtml_MeisaiSearch_TableSubHeader(xTempSubHeaderKeyCode, xColspan, xIdx)
                xPrevSubHeaderKeyCode = xTempSubHeaderKeyCode
            End If
        Case P_CON_CHOURI_KBN_TENPO
            '店舗メニュー/メニュー（店舗ログイン時）
            xColspan = 16
            xTempSubHeaderKeyCode = cfTryCLng(apMeisaiDBResult.RecordTbl(1, xIdx),0)
            If Not apblnIsTenpo And xTempSubHeaderKeyCode <> xPrevSubHeaderKeyCode Then
                'ｷｰﾌﾞﾚｲｸ時にサブヘッダを出力（本部ログイン時のみ）
                Call asCreateHtml_MeisaiSearch_TableSubHeader(xTempSubHeaderKeyCode, xColspan, xIdx)
                xPrevSubHeaderKeyCode = xTempSubHeaderKeyCode
            End If
        Case Else
            '半製品の時はサブヘッダの出力は無し
        End Select
        
        '■明細の出力
        Call asCreateHtml_MeisaiSearch_TableField(xIdx)
    Next
End If
%>
</table>
<%
    '■ページボタン部 と ページ内複数選択処理ボタン部出力（明細下部）
    Call asCreateHtml_MeisaiButtonBlock(xMaxPage, "_bottom")
%>
<input type="hidden" id="hidMeisaiSearchResult" value="0" />
<input type="hidden" id="strWorkCreateDate"     value="<% cwStr(apstrWorkCreateDate) %>" />
<input type="hidden" id="lngRecordCnt"          value="<% cwStr(apMeisaiDBResult.RecordCnt) %>" />
<input type="hidden" id="hidCurrentPage"        value="<% cwStr(aplngCurrentPage) %>" />
<input type="hidden" id="hidMaxPage"            value="<% cwStr(xMaxPage) %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="hidMeisaiChouriKouteiKubun"     value="<% cwStr(aplngChouriKouteiKubun) %>" />
<input type="hidden" id="hidMeisaiReferGyotaiMenuFlg"     value="<% cwStr(cfIIf(apblnReferGyotaiMenuFlg,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_CreateStatus"           value="<% cwStr(cfIIf(apblnIsDisplay_CreateStatus,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_OpenTCF090Buttons"      value="<% cwStr(cfIIf(apblnIsDisplay_OpenTCF090Buttons,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_KoukaiStatus"           value="<% cwStr(cfIIf(apblnIsDisplay_KoukaiStatus,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_KoukaiSetteiButtons"    value="<% cwStr(cfIIf(apblnIsDisplay_KoukaiSetteiButtons,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_OpenTCR120Button"       value="<% cwStr(cfIIf(apblnIsDisplay_OpenTCR120Button,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_OpenTCF100Button"       value="<% cwStr(cfIIf(apblnIsDisplay_OpenTCF100Button,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_UpdateDatetime"         value="<% cwStr(cfIIf(apblnIsDisplay_UpdateDatetime,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_LatestKoukaiDatetime"   value="<% cwStr(cfIIf(apblnIsDisplay_LatestKoukaiDatetime,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_MenuNewOldKubun"        value="<% cwStr(cfIIf(apblnIsDisplay_MenuNewOldKubun,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_StartDate"              value="<% cwStr(cfIIf(apblnIsDisplay_StartDate,1,0)) %>" />
<input type="hidden" id="hidMeisaiIsDisplay_SelectedLayout"         value="<% cwStr(cfIIf(apblnIsDisplay_SelectedLayout,1,0)) %>" />
<input type="hidden" id="hidMeisaiZeihyojiKubun"     value="<% cwStr(aplngZeihyojiKubun) %>" />

<%
End Sub

Sub asCreateHtml_MeisaiButtonBlock(ByVal vlngMaxPage, ByVal vIdSuffix)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiButtonBlock()
'*  機能概要    : 明細ページボタン部のHTMLを作成
'*  引数        : ByVal vlngMaxPage : 最大ページ
'*              : ByVal vIdSuffix   : HTMLのIDサフィックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.6   No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
<table>
<tr>
    <td>
    <%'■ページボタン部 
    Call asCreateHtml_MeisaiPageButtons(vlngMaxPage, vIdSuffix)
    %>
    </td>
    <%'■ページ内複数選択処理ボタン部
    If apblnIsDisplay_OpenTCF090Buttons Or apblnIsDisplay_OpenTCR120Button Or apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCF100Button Then
    %>
    <td>
        <%Call asCreateHtml_MeisaiMultiDataShoriButtons()%>
    </td>
    <%End If%>
</tr>
</table>
<%
End Sub

Sub asCreateHtml_MeisaiPageButtons(ByVal vlngMaxPage, ByVal vIdSuffix)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiPageButtons()
'*  機能概要    : 明細ページボタン部のHTMLを作成
'*  引数        : ByVal vlngMaxPage : 最大ページ
'*              : ByVal vIdSuffix   : HTMLのIDサフィックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    
    Dim xVisibleBtnPrev     '前ページボタン表示スタイル
    Dim xVisibleBtnNext     '次ページボタン表示スタイル
    Dim xIdx
    
    xVisibleBtnPrev = "hidden"
    xVisibleBtnNext = "hidden"
    If aplngCurrentPage > 1 Then
        xVisibleBtnPrev = "visible"
    End If
    If apMeisaiDBResult.RecordCnt > 0 And aplngCurrentPage < vlngMaxPage Then
        xVisibleBtnNext = "visible"
    End If
%>
<table id="tblPageButtons<% cwStr(vIdSuffix) %>">
<tr>
    <td width="45px">
        <img name="imgPagePrev2" id="imgPagePrev2_MeisaiSearch<% cwStr(vIdSuffix) %>" src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV2) %>"
         class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img name="imgPagePrev1" id="imgPagePrev_MeisaiSearch<% cwStr(vIdSuffix) %>" src="<% cwStr(G_CON_IMG_BTN_PAGE_PREV) %>"
         class="img_button" style="visibility:<% cwStr(xVisibleBtnPrev) %>;" alt="前ページに戻る" title="前ページに戻る"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="160px" class="cell_right" nowrap>
        <select name="lngCurrentPage" id="lngCurrentPage<% cwStr(vIdSuffix) %>" class="selNum4" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% If apMeisaiDBResult.RecordCnt > 0 Then %>
        <%  For xIdx = 1 To vlngMaxPage %>
            <option value="<% cwStr(xIdx) %>" <% cwStr(cfCompareToSelected(xIdx, aplngCurrentPage)) %>><% cwStr(xIdx) %></option>
        <%  Next %>
        <% Else %>
            <option value="0" selected>0</option>
        <% End If %>
        </select>
        /<% cwStr(vlngMaxPage) %>ページ
    </td>
    <td width="80px" class="cell_left" nowrap>
        （<% cwStr(aplngDataCount) %>件）
    </td>
    <td width="45px">
        <img name="imgPageNext1" id="imgPageNext_MeisaiSearch<% cwStr(vIdSuffix) %>" src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT) %>"
         class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="次ページに進む" title="次ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="45px">
        <img name="imgPageNext2" id="imgPageNext2_MeisaiSearch<% cwStr(vIdSuffix) %>" src="<% cwStr(G_CON_IMG_BTN_PAGE_NEXT2) %>"
         class="img_button" style="visibility:<% cwStr(xVisibleBtnNext) %>;" alt="最終ページに進む" title="最終ページに進む"
         onclick="asReDisplay_MeisaiSearch(this);" />
    </td>
    <td width="160px" class="cell_right" style="padding-right: 10px" nowrap>
        表示件数
        <select name="lngMeisaiDisplayCount" id="lngMeisaiDisplayCount<% cwStr(vIdSuffix) %>" onfocus="this.prevValue=this.value;" onchange="asReDisplay_MeisaiSearch(this);">
        <% For xIdx = 0 To UBound(aparrMaxCount) %>
            <option value="<% cwStr(aparrMaxCount(xIdx)) %>" <% cwStr(cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx))) %>><% cwStr(aparrMaxCount(xIdx)) %></option>
        <% Next %>
        </select>
        件
    </td>
</tr>
</table>
<%

End Sub

Sub asCreateHtml_MeisaiMultiDataShoriButtons()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiMultiDataShoriButtons()
'*  機能概要    : 明細複数データ処理ボタン部のHTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    If Not(apblnIsDisplay_OpenTCF090Buttons Or apblnIsDisplay_OpenTCR120Button Or apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCF100Button) Then
        Exit Sub
    End If
%>
<table name="tblMultiDataShoriButtons">
<%'★上段★'%>
<tr>
    <%If apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCR120Button Then%>
    <td width="140px">
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE) %>" class="img_button" alt="ページ内全選択" title="ページ内全選択"
         onclick="$('#divResult_MeisaiSearch input.chkKoukaiSettei, #divResult_MeisaiSearch input.chkPreviewKouteihyo').prop('checked', true);" />
    </td>
    <%End If%>
    <%'公開処理関連ボタン %>
    <%If apblnIsDisplay_KoukaiSetteiButtons Then%>
    <td width="100px">
        <img src="<% cwStr(G_CON_IMG_BTN_START_KOUKAI) %>" name="imgExecuteKoukai_Start" class="img_button" alt="公開開始" title="公開開始" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_START) %>, 9999)" />
    </td>
    <td width="70px" style="padding-right:25px">
        <img src="<% cwStr(G_CON_IMG_BTN_RESUME_KOUKAI) %>" name="imgExecuteKoukai_Resume" class="img_button" alt="公開再開" title="公開再開" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME) %>, 9999)" />
    </td>
    <%End If%>
    <%'工程表出力処理関連ボタン（店舗ログイン時は『作成完了データ』非表示） %>
    <%If apblnIsDisplay_OpenTCR120Button Then %>
    <td width="110px">
        <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_CREATED_DATA) %>" name="imgPreview_CreatedData" class="img_button <%cwStr(cfIIf(apblnIsTenpo, " nodisp","")) %>" alt="作成完了データ" title="作成完了データ" onclick="asDataCheck_TCR120(this.name, 9999)" />
    </td>
    <%End If%>
    <%If Not apblnIsTenpo Then %>
    <td rowspan="2">
        <img src="<% cwStr(G_CON_IMG_BTN_SHOW_BUTTON_DESCRIPTION) %>" class="img_button" alt="ボタン説明" title="ボタン説明"
         onclick="asShowLayer('divButtonDescription')" />
    </td>
    <%End If%>
</tr>
<%'★下段★'%>
<tr>
    <%If apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCR120Button Then%>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE) %>" class="img_button" alt="ページ内全選択解除" title="ページ内全選択解除"
         onclick="$('#divResult_MeisaiSearch input.chkKoukaiSettei, #divResult_MeisaiSearch input.chkPreviewKouteihyo').prop('checked', false);"
    </td>
    <%End If%>
    <%'公開処理関連ボタン %>
    <%If apblnIsDisplay_KoukaiSetteiButtons Then%>
    <td>
        <img src="<% cwStr(G_CON_IMG_BTN_KOUKAI_LATEST_DATA) %>" name="imgExecuteKoukai_LatestData" class="img_button" alt="最新データを公開" title="最新データを公開" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA) %>, 9999)" />
    </td>
    <td style="padding-right:25px">
        <img src="<% cwStr(G_CON_IMG_BTN_STOP_KOUKAI) %>" name="imgExecuteKoukai_Stop" class="img_button" alt="公開停止" title="公開停止" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP) %>, 9999)" />  
    </td>
    <%End If%>
    <%'工程表出力処理関連ボタン %>
    <%If apblnIsDisplay_OpenTCR120Button Then %>
    <td>
        <% If apblnIsTenpo Then %>
        <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_RECTANGLE) %>" name="imgPreview_KoukaiData" class="img_button" alt="プレビュー" title="プレビュー" onclick="asDataCheck_TCR120(this.name, 9999)" />
        <% Else %>
        <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_KOUKAI_DATA) %>" name="imgPreview_KoukaiData" class="img_button" alt="公開中データ" title="公開中データ" onclick="asDataCheck_TCR120(this.name, 9999)" />
        <% End If %>
    </td>
    <%End If%>
</tr>
</table>
<%

End Sub

Sub asCreateHtml_ButtonDescriptionLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ButtonDescriptionLayer()
'*  機能概要    : ボタン説明レイヤ
'*  引数        : 無し
'*  備考        : 表示制御にかかわる変数についてメモ
'*              : ・apblnIsDisplay_OpenTCF090Buttons  ：明細部表示項目選択「各操作ボタン」
'*              : ・apblnIsDisplay_OpenTCR120Button   ：明細部表示項目選択「工程表出力」
'*              : ・apblnIsDisplay_KoukaiSetteiButtons：明細部表示項目選択「各公開設定ボタン」
'*              : ・apblnIsDisplay_OpenTCF100Button   ：明細部表示項目選択「変更履歴」
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Dim xLayerWidth
    
    If Not(apblnIsDisplay_OpenTCF090Buttons Or apblnIsDisplay_OpenTCR120Button Or apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCF100Button) Then
        '表示ボタン無し時は不要
        Exit Sub
    End If
    
    If apblnIsTenpo Then
        xLayerWidth = "690px"
    Else
        If apblnIsDisplay_KoukaiSetteiButtons Then
            xLayerWidth = "870px"
        ElseIf apblnIsDisplay_OpenTCF090Buttons Then
            xLayerWidth = "730px"
        ElseIf apblnIsDisplay_OpenTCR120Button Then
            xLayerWidth = "720px"
        ElseIf apblnIsDisplay_OpenTCF100Button Then
            xLayerWidth = "460px"
        End If
    End If
    
%>
<div id="divButtonDescription" class="PopupWrapper" style="width: <% cwStr(xLayerWidth) %>">
    <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_LAYER) %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser"
     onclick="cfClosePopup();">
    <div class="divTitleBox1">
        <div class="divTitleBox2">
            <div class="divTitleBox3">ボタン説明</div>
        </div>
    </div>
    <%'レイヤメイン領域'%>
    <div id="divMain_ButtonDescription">
        
        <%
        If apblnIsTenpo Then
        %>
        <div id="divOtherButtons_ButtonDescription" style="margin-top: 15px;">
            <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header cell_center cell_OtherButtons" style="width:130px">
                    ボタン
                </td>
                <td class="cell_header cell_center cell_OtherButtons">
                    説明
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE) %>" alt="ページ内全選択" title="ページ内全選択" />
                </td>
                <td class="cell_field cell_ButtonDescription">
                    ・ページ内の[工程表出力]列のチェックボックスに一括でチェックを入れる場合に使用します<br>
                    ・一覧枠外の操作ボタンを押すと、チェックが入っているメニュー・半製品に対して一括で処理を実行します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE) %>" alt="ページ内全選択解除" title="ページ内全選択解除" />
                </td>
                <td class="cell_field cell_ButtonDescription">
                    ・ページ内の[工程表出力]列のチェックボックスのチェックを一括で外す場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_RECTANGLE) %>" alt="プレビュー" title="プレビュー" />
                </td>
                <td class="cell_field cell_ButtonDescription">
                    ・工程表の出力を行う場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_SHOW_HISTORY) %>" alt="履歴" title="履歴" />
                </td>
                <td class="cell_field cell_ButtonDescription">
                    ・調理工程表の変更履歴の確認を行う場合に使用します
                </td>
            </tr>
            </table>
        </div>
        <%
        Else
            If apblnIsDisplay_OpenTCF090Buttons Or apblnIsDisplay_OpenTCR120Button Then
        %>
        <div id="divCreateStatus_ButtonDescription" style="margin-top: 15px;">
            <span id="spanCreateStatus_ButtonDescription">■作成ステータスと操作ボタン説明</span>
            <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header cell_center cell_CreateStatus_L" style="width:130px" rowspan="2">
                    操作ボタン
                </td>
                <td class="cell_header cell_center cell_CreateStatus_R" colspan="4">
                    作成ステータス
                </td>
                <td class="cell_header cell_center cell_CreateStatus_R" rowspan="2">
                    説明
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_center cell_CreateStatus_R" style="width:40px">
                    未作成
                </td>
                <td class="cell_header cell_center cell_CreateStatus_R" style="width:55px">
                    一時保存
                </td>
                <td class="cell_header cell_center cell_CreateStatus_R" style="width:55px">
                    作成完了
                </td>
                <td class="cell_header cell_center cell_CreateStatus_R" style="width:120px">
                    作成完了<br>(一時保存データ有)
                </td>
            </tr>
            <%  If apblnIsDisplay_OpenTCF090Buttons Then %>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_NEW_CREATE_SQUARE) %>" alt="新規作成" title="新規作成" />
                </td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_ButtonDescription">
                    ・調理工程表の新規作成を行う場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_EDIT_ORANGE) %>" alt="編集" title="編集" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_ButtonDescription">
                    ・調理工程表の編集・削除を行う場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_CHANGE_LAYOUT_AND_EDIT) %>" alt="レイアウトを変更して編集" title="レイアウトを変更して編集" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_ButtonDescription">
                    ・ﾚｲｱｳﾄを変更して調理工程表の編集を行う場合に使用します<br>
                    ※ﾚｲｱｳﾄの一括変更は画面上部の「ﾚｲｱｳﾄ一括変更」から可能です
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_COPY_SQUARE_YELLOW) %>" alt="複写" title="複写" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_ButtonDescription">
                    ・対象ﾒﾆｭｰを元に別ﾒﾆｭｰの調理工程表を作成する場合に使用します<br>
                    ※調理工程表の一括複写は画面上部の「調理工程表の複写」から可能です
                </td>
            </tr>
            <%  End If %>
            <%  If apblnIsDisplay_OpenTCR120Button Then %>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_CREATED_DATA) %>" alt="作成完了データ" title="作成完了データ" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_ButtonDescription">
                    ・作成完了ﾃﾞｰﾀの出力を行う場合に使用します
                </td>
            </tr>
            <%  End If %>
            </table>
        </div>
        <%
            End If
        %>
        
        <%
            If apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCR120Button Then
        %>
        <div id="divKoukaiStatus_ButtonDescription" style="margin-top: 15px;">
            <span id="spanKoukaiStatus_ButtonDescription">■公開ステータスと公開ボタン説明</span>
            <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header cell_center cell_KoukaiStatus_L" style="width:130px" rowspan="2">
                    公開設定ボタン
                </td>
                <td class="cell_header cell_center cell_KoukaiStatus_R" colspan="5">
                    公開ステータス
                </td>
                <td class="cell_header cell_center cell_KoukaiStatus_R" rowspan="2">
                    説明
                </td>
            </tr>
            <tr>
                <td class="cell_header cell_center cell_KoukaiStatus_R" style="width:40px">
                    未公開
                </td>
                <td class="cell_header cell_center cell_KoukaiStatus_R" style="width:40px">
                    公開中
                </td>
                <td class="cell_header cell_center cell_KoukaiStatus_R" style="width:130px">
                    公開中<br>(最新未公開データ有)
                </td>
                <td class="cell_header cell_center cell_KoukaiStatus_R" style="width:130px">
                    公開停止<br>(最新未公開データ有)
                </td>
                <td class="cell_header cell_center cell_KoukaiStatus_R" style="width:55px">
                    公開停止
                </td>
            </tr>
            <%  If apblnIsDisplay_KoukaiSetteiButtons Then %>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_START_KOUKAI) %>" alt="公開開始" title="公開開始" />
                </td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_ButtonDescription">
                    ・対象のﾒﾆｭｰ・半製品を使用できる全店舗に調理工程表の公開を行う場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_KOUKAI_LATEST_DATA) %>" alt="最新データを公開" title="最新データを公開" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_ButtonDescription">
                    ・対象のﾒﾆｭｰ・半製品を使用できる全店舗に最新ﾃﾞｰﾀの公開を行う場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_RESUME_KOUKAI) %>" alt="公開再開" title="公開再開" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_ButtonDescription">
                    ・対象のﾒﾆｭｰ・半製品を使用できる全店舗に公開の再開を行う場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_STOP_KOUKAI) %>" alt="公開停止" title="公開停止" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_ButtonDescription">
                    ・全店舗に対して公開の停止を行う場合に使用します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_SETTING_KOUKAISAKI) %>" alt="公開先設定" title="公開先設定" />
                </td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_ButtonDescription">
                    ・店舗ごとに公開・非公開の設定を行う場合に使用します
                </td>
            </tr>
            <%  End If %>
            <%  If apblnIsDisplay_OpenTCR120Button Then %>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_KOUKAI_DATA) %>" alt="公開中ﾃﾞｰﾀ" title="公開中ﾃﾞｰﾀ" />
                </td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center">〇</td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_center"></td>
                <td class="cell_field cell_ButtonDescription">
                    ・公開中ﾃﾞｰﾀの出力を行う場合に使用します
                </td>
            </tr>
            <%  End If %>
            </table>
            ※公開先設定の設定内容により、公開ｽﾃｰﾀｽには一部公開・一部非公開も表示されます
        </div>
        <%
            End If
        %>
        
        <%
            If apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCR120Button Or apblnIsDisplay_OpenTCF100Button Then
        %>
        <div id="divOtherButtons_ButtonDescription" style="margin-top: 15px;">
            <span id="spanOtherButtons_ButtonDescription">■その他ボタン説明</span>
            <table width="100%" class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header cell_center cell_OtherButtons" style="width:130px">
                    ボタン
                </td>
                <td class="cell_header cell_center cell_OtherButtons">
                    説明
                </td>
            </tr>
            <%  If apblnIsDisplay_KoukaiSetteiButtons Or apblnIsDisplay_OpenTCR120Button Then %>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_INPAGE) %>" alt="ページ内全選択" title="ページ内全選択" />
                </td>
                <td class="cell_field cell_ButtonDescription">
                    ・ページ内の[公開設定][工程表出力]列のチェックボックスに一括でチェックを入れる場合に使用します<br>
                    ・一覧枠外の操作ボタンを押すと、チェックが入っているメニュー・半製品に対して一括で処理を実行します
                </td>
            </tr>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL_INPAGE) %>" alt="ページ内全選択解除" title="ページ内全選択解除" />
                </td>
                <td class="cell_field cell_ButtonDescription">
                    ・ページ内の[公開設定][工程表出力]列のチェックボックスのチェックを一括で外す場合に使用します
                </td>
            </tr>
            <%  End If %>
            <%  If apblnIsDisplay_OpenTCF100Button Then %>
            <tr>
                <td class="cell_field">
                    <img src="<% cwStr(G_CON_IMG_BTN_SHOW_HISTORY) %>" alt="履歴" title="履歴" />
                </td>
                <td class="cell_field cell_ButtonDescription">
                    ・調理工程表の変更履歴の確認を行う場合に使用します
                </td>
            </tr>
            <%  End If %>
            </table>
        </div>
        <%
            End If
        End If
        %>
    </div>
</div>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader(ByVal vIsMaskLeft)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : ByVal vIsMaskLeft : 明細固定列用の場合True
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xstrCodeLabel   'ﾒﾆｭｰｺｰﾄﾞ/食材ｺｰﾄﾞ
    Dim xstrNameLabel   'ﾒﾆｭｰ名称/食材名称
    Dim xstrStartDateLabel   'ﾒﾆｭｰ開始日/半製品開始日

    If aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN Then
        xstrCodeLabel = "食材ｺｰﾄﾞ"
        xstrNameLabel = "食材名称"
        xstrStartDateLabel = "半製品開始日"
    Else
        xstrCodeLabel = "ﾒﾆｭｰｺｰﾄﾞ"
        xstrNameLabel = "ﾒﾆｭｰ名称"
        xstrStartDateLabel = "ﾒﾆｭｰ開始日"
    End If
%>
<tr>
    <td class="cell_header cell_center" width="100px" nowrap><% cwStr(xstrCodeLabel) %></td>
    <td class="cell_header cell_center" width="200px" nowrap><% cwStr(xstrNameLabel) %></td>
    <%
    If Not vIsMaskLeft Then
    %>
    <%If Not apblnIsTenpo And aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then %>
        <td class="cell_header cell_center" width="150px" nowrap>業態ﾒﾆｭｰの調理工程表</td>
    <%End If %>
    <%If apblnIsDisplay_CreateStatus Then %>
    <td class="cell_header cell_center" width="160px" nowrap>作成ｽﾃｰﾀｽ</td>
    <%End If%>
    <%If apblnIsDisplay_OpenTCF090Buttons Then %>
    <td class="cell_header cell_center" width="<%cwStr(cfIIF(aplngChouriKouteiKubun = P_CON_CHOURI_KBN_HANSEIHIN,"200px","270px")) %>" nowrap>操作</td>
    <%End If%>
    <%If apblnIsDisplay_KoukaiStatus Then %>
    <td class="cell_header cell_center" width="160px" nowrap>公開ｽﾃｰﾀｽ</td>
    <%End If%>
    <%If apblnIsDisplay_KoukaiSetteiButtons Then %>
    <td class="cell_header cell_center" width="<%cwStr(cfIIF(aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO,"200px","280px")) %>" colspan="2" nowrap>公開設定</td>
    <%End If%>
    <%If apblnIsDisplay_OpenTCR120Button Then %>
    <td class="cell_header cell_center" width="<%cwStr(cfIIF(apblnIsTenpo,"110px","230px")) %>" colspan="2" nowrap>工程表出力</td>
    <%End If%>
    <%If apblnIsDisplay_OpenTCF100Button Then %>
    <td class="cell_header cell_center" width="80px" nowrap>変更履歴</td>
    <%End If%>
    <%If apblnIsDisplay_UpdateDatetime Then %>
    <td class="cell_header cell_center" width="160px" nowrap>調理工程表更新日時</td>
    <%End If%>
    <%If apblnIsDisplay_LatestKoukaiDatetime Then %>
    <td class="cell_header cell_center" width="160px" nowrap>最終公開日時</td>
    <%End If%>
    <%If apblnIsTenpo Then %>
    <td class="cell_header cell_center" width="160px" nowrap>前回公開日時</td>
    <%End If%>
    <%If apblnIsDisplay_MenuNewOldKubun Then %>
    <td class="cell_header cell_center" width="60px" nowrap>新区分</td>
    <%End If%>
    <%If apblnIsDisplay_StartDate Then %>
    <td class="cell_header cell_center" width="100px" nowrap><% cwStr(xstrStartDateLabel) %></td>
    <%End If%>
    <%If apblnIsDisplay_SelectedLayout Then %>
    <td class="cell_header cell_center" width="200px" nowrap>選択レイアウト</td>
    <%End If%>
    <%
    End If
    %>

</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableSubHeader(ByVal vlngKeyCode, ByVal vlngColspan, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableSubHeader()
'*  機能概要    : ﾒﾆｭｰ検索時のサブヘッダ出力
'*  引数        : ByVal vlngKeyCode : 業態CD or 店舗CD（IN）
'*              : ByVal vlngColspan : 列数（IN）
'*              : ByVal vIdx : インデックス（IN）
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xStrSubHeaderLabel
    'ラベルのセット（コード + 名称）
    xStrSubHeaderLabel = vlngKeyCode & " " & apMeisaiDBResult.RecordTbl(2, vIdx)
%>
<tr>
    <td class="cell_header2 cell_left" width="100px" colspan="<%cwStr(vlngColspan) %>" nowrap><% cwStr(xStrSubHeaderLabel) %></td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField_MaskLeft(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField_MaskLeft()
'*  機能概要    : 明細固定列のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
    Const IDX_MENU_CODE                            =  4
    Const IDX_MENU_NAME                            =  5
%>
<tr>
    <%'ﾒﾆｭｰｺｰﾄﾞ/食材ｺｰﾄﾞ %>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>
    </td>
    <%'ﾒﾆｭｰ名称/食材名称 %>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
    </td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Const IDX_GYOTAI_CODE                          =  0
    Const IDX_TENPO_CODE                           =  1
    Const IDX_GYOTAI_TENPO_NAME                    =  2
    Const IDX_MENU_KUBUN                           =  3
    Const IDX_MENU_CODE                            =  4
    Const IDX_MENU_NAME                            =  5
    Const IDX_MENU_NEWOLD_KUBUN                    =  6
    Const IDX_MENU_START_DATE                      =  7
    Const IDX_GYOTAI_CHOURI_KOUTEIHYO_EXIST_KUBUN  =  8
    Const IDX_CREATE_STATUS                        =  9
    Const IDX_KOUTEIHYO_ID                         = 10
    Const IDX_CHOURI_KOUTEI_KUBUN                  = 11
    Const IDX_SELECTED_LAYOUT_CODE                 = 12
    Const IDX_SELECTED_LAYOUT_NAME                 = 13
    Const IDX_KOUKAI_STATUS                        = 14
    Const IDX_HIKOUKAI_TENPO_EXIST_KUBUN           = 15
    Const IDX_LATEST_KOUTEIHYO_RIREKI_ID           = 16
    Const IDX_RIREKI_COUNT                         = 17
    Const IDX_KOUTEIHYO_UPDATE_DATETIME            = 18
    Const IDX_LATEST_KOUKAI_DATETIME               = 19
    Const IDX_PREV_KOUKAI_DATETIME                 = 20

    Dim xblnExistGyotaiKouteihyoFlg '業態ﾒﾆｭｰの調理工程表存在ﾌﾗｸﾞ
    Dim xlngCreateStatus            '作成ステータス
    Dim xlngKoukaiStatus            '公開ステータス
    Dim xblnExistHikoukaiTenpoFlg   '非公開店舗存在ﾌﾗｸﾞ
    Dim xlngRirekiCount             '履歴数
    Dim xlngMenuNewOldKubun         '新旧区分
    Dim xTempKoukaiChkClass         '公開設定部のチェックボックスのClass
    Dim xTemp

    xblnExistGyotaiKouteihyoFlg = (cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CHOURI_KOUTEIHYO_EXIST_KUBUN, vIdx),0) = 1)
    xlngCreateStatus = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_CREATE_STATUS, vIdx),P_CON_CREATE_STATUS_NOT_CREATED)
    xlngKoukaiStatus = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_KOUKAI_STATUS, vIdx),P_CON_KOUKAI_STATUS_MIKOUKAI)
    xblnExistHikoukaiTenpoFlg = (cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_HIKOUKAI_TENPO_EXIST_KUBUN, vIdx),0) = 1)
    xlngRirekiCount = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_RIREKI_COUNT, vIdx),0)
    xlngMenuNewOldKubun = cfTryCLng(apMeisaiDBResult.RecordTbl(IDX_MENU_NEWOLD_KUBUN, vIdx),P_CON_NEWOLD_KBN_OLD)

%>
<tr>
    <%'ﾒﾆｭｰｺｰﾄﾞ/食材ｺｰﾄﾞ %>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>
        <%'他機能呼び出し用の値を保持 %>
        <input type="hidden" id="lngGyotaiCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_CODE, vIdx)) %>" />
        <input type="hidden" id="lngTenpoCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_TENPO_CODE, vIdx)) %>" />
        <input type="hidden" id="strMenuCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_CODE, vIdx)) %>" />
        <input type="hidden" id="lngMenuKubun_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_KUBUN, vIdx)) %>" />
        <input type="hidden" id="lngMenuNewOldKubun_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NEWOLD_KUBUN, vIdx)) %>" />
        <input type="hidden" id="lngLayoutCode_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SELECTED_LAYOUT_CODE, vIdx)) %>" />
        <input type="hidden" id="strKouteihyoId_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_KOUTEIHYO_ID, vIdx)) %>" />
        <input type="hidden" id="strGyotaiTenpoName_<%cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_GYOTAI_TENPO_NAME, vIdx)) %>" />
        <input type="hidden" id="strMenuName_<%cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>" />
        <input type="hidden" id="strLayoutName_<%cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_SELECTED_LAYOUT_NAME, vIdx)) %>" />
        <input type="hidden" id="strLatestKouteihyoRirekiId_<% cwStr(vIdx) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(IDX_LATEST_KOUTEIHYO_RIREKI_ID, vIdx)) %>" />
    </td>
    <%'ﾒﾆｭｰ名称/食材名称 %>
    <td class="cell_field cell_left" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_MENU_NAME, vIdx)) %>
    </td>
    <%If Not apblnIsTenpo And aplngChouriKouteiKubun = P_CON_CHOURI_KBN_TENPO Then %>
    <%'業態ﾒﾆｭｰの調理工程表（店舗ﾒﾆｭｰ検索時のみ） %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(afGetGyotaiChouriKouteihyoExistLabel(xblnExistGyotaiKouteihyoFlg)) %>
    </td>
    <%End If %>
    <%If apblnIsDisplay_CreateStatus Then %>
    <%'作成ｽﾃｰﾀｽ %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(afGetCreateStatusLabel(xlngCreateStatus)) %>
    </td>
    <%End If%>
    <%If apblnIsDisplay_OpenTCF090Buttons Then %>
    <%'操作 %>
    <td class="cell_field cell_center" nowrap>
        <table>
        <tr>
            <td width="70px">
                <%If afGetNotCreatedFlg(xlngCreateStatus) Then%>
                <img src="<% cwStr(G_CON_IMG_BTN_NEW_CREATE_SQUARE) %>" name="imgOpenTCF090_New" class="img_button" alt="新規作成" title="新規作成" onclick="afOpenPopup_TCF090(this.name, <%cwStr(vIdx) %>)" />
                <%Else%>
                <img src="<% cwStr(G_CON_IMG_BTN_EDIT_ORANGE) %>" name="imgOpenTCF090_Edit" class="img_button" alt="編集" title="編集" onclick="afOpenPopup_TCF090(this.name, <%cwStr(vIdx) %>)" />
                <%End If%>
            </td>
            <td width="130px">
                <%If Not afGetNotCreatedFlg(xlngCreateStatus) Then%>
                <img src="<% cwStr(G_CON_IMG_BTN_CHANGE_LAYOUT_AND_EDIT) %>" name="imgChangeLayoutAndEdit" class="img_button" alt="レイアウトを変更して編集" title="レイアウトを変更して編集" onclick="afOpenPopup_TCF090(this.name, <%cwStr(vIdx) %>)" />
                <%End If%>
            </td>
            <%If aplngChouriKouteiKubun <> P_CON_CHOURI_KBN_HANSEIHIN Then %>
            <td width="70px">
                <%If afGetCreateCompleteFlg(xlngCreateStatus) Then %>
                <img src="<% cwStr(G_CON_IMG_BTN_COPY_SQUARE_YELLOW) %>" name="imgCopyKouteihyo" class="img_button" alt="複写" title="複写" onclick="afOpenPopup_TCF090(this.name, <%cwStr(vIdx) %>)" />
                <%End If%>
            </td>
            <%End If%>
        </tr>
        </table>
    </td>
    <%End If%>
    <%If apblnIsDisplay_KoukaiStatus Then %>
    <%'公開ステータス %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(afGetKoukaiStatusLabel(xlngCreateStatus, xlngKoukaiStatus, xblnExistHikoukaiTenpoFlg)) %>
    </td>
    <%End If%>
    <%If apblnIsDisplay_KoukaiSetteiButtons Then %>
    <%'公開設定 %>
    <td class="cell_field cell_center" width="10px" nowrap>
        <%If afGetCreateCompleteFlg(xlngCreateStatus) Then
            xTempKoukaiChkClass = "chkKoukaiSettei"
            '表示されているボタン内容をクラスで保持(公開開始/最新データを公開)
            xTemp = afGetKoukaiButtonKubun(xlngCreateStatus, xlngKoukaiStatus)
            If xTemp <> 0 Then
                xTempKoukaiChkClass = xTempKoukaiChkClass & " chkKoukaiBtnKubun_" & xTemp
            End If
            '表示されているボタン内容をクラスで保持(公開停止/公開再開)
            xTemp = afGetStopResumeButtonKubun(xlngCreateStatus, xlngKoukaiStatus)
            If xTemp <> 0 Then
                xTempKoukaiChkClass = xTempKoukaiChkClass & " chkKoukaiBtnKubun_" & xTemp
            End If
        %>
        <input type="checkbox" class="<%cwStr(xTempKoukaiChkClass) %>" id="blnKoukaiSettei_<%cwStr(vIdx)%>" value="<%cwStr(vIdx)%>" />
        <%End If%>
    </td>
    <td class="cell_field cell_center" nowrap>
        <table>
        <tr>
            <td width="120px">
                <%Select Case afGetKoukaiButtonKubun(xlngCreateStatus, xlngKoukaiStatus)
                  Case P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_START%>
                <img src="<% cwStr(G_CON_IMG_BTN_START_KOUKAI) %>" name="imgExecuteKoukai_Start" class="img_button" alt="公開開始" title="公開開始" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_START) %>, <%cwStr(vIdx) %>)" />
                <%Case P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA%>
                <img src="<% cwStr(G_CON_IMG_BTN_KOUKAI_LATEST_DATA) %>" name="imgExecuteKoukai_LatestData" class="img_button" alt="最新データを公開" title="最新データを公開" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA) %>, <%cwStr(vIdx) %>)" />
                <%End Select%>
            </td>
            <td width="70px">
                <%Select Case afGetStopResumeButtonKubun(xlngCreateStatus, xlngKoukaiStatus)
                  Case P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP%>
                <img src="<% cwStr(G_CON_IMG_BTN_STOP_KOUKAI) %>" name="imgExecuteKoukai_Stop" class="img_button" alt="公開停止" title="公開停止" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP) %>, <%cwStr(vIdx) %>)" />
                <%Case P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME%>
                <img src="<% cwStr(G_CON_IMG_BTN_RESUME_KOUKAI) %>" name="imgExecuteKoukai_Resume" class="img_button" alt="公開再開" title="公開再開" onclick="asExecute_TCP130(<%cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME) %>, <%cwStr(vIdx) %>)" />
                <%End Select%>
            </td>
            <%If aplngChouriKouteiKubun <> P_CON_CHOURI_KBN_TENPO Then %>
            <td width="70px">
                <%If afGetCreateCompleteFlg(xlngCreateStatus) Then %>
                <img src="<% cwStr(G_CON_IMG_BTN_SETTING_KOUKAISAKI) %>" name="imgOpenTCF110" class="img_button" alt="公開先設定" title="公開先設定" onclick="afOpenPopup_TCF110(<%cwStr(vIdx) %>)" />
                <%End If%>
            </td>
            <%End If %>
        </tr>
        </table>
    </td>
    <%End If%>
    <%If apblnIsDisplay_OpenTCR120Button Then %>
    <%'工程表出力%>
    <td class="cell_field cell_center" width="10px" nowrap>
        <%If afGetCreateCompleteFlg(xlngCreateStatus) Then %>
        <input type="checkbox" class="chkPreviewKouteihyo <%cwStr(cfIIf(apblnIsTenpo,""," chkPreviewKouteihyo_Created"))%> <%cwStr(cfIIF(afGetIsKoukaiFlg(xlngKoukaiStatus)," chkPreviewKouteihyo_Koukai", "")) %>" id="blnPreviewKouteihyo_<%cwStr(vIdx)%>" value="<%cwStr(vIdx)%>" />
        <%End If%>
    </td>
    <td class="cell_field cell_center" nowrap>
        <table>
        <tr>
            <%If Not apblnIsTenpo Then '(店舗ログイン時は『作成完了データ』非表示)%>
            <td width="110px">
                <%If afGetCreateCompleteFlg(xlngCreateStatus) Then %>
                <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_CREATED_DATA) %>" name="imgPreview_CreatedData" class="img_button" alt="作成完了データ" title="作成完了データ" onclick="asDataCheck_TCR120(this.name, <%cwStr(vIdx) %>)" />
                <%End If %>
            </td>
            <%End If%>
            <td width="110px">
                <%If afGetIsKoukaiFlg(xlngKoukaiStatus) Then%>
                <%  If apblnIsTenpo Then %>
                <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_RECTANGLE) %>" name="imgPreview_KoukaiData" class="img_button" alt="プレビュー" title="プレビュー" onclick="asDataCheck_TCR120(this.name, <%cwStr(vIdx) %>)" />
                <%  Else %>
                <img src="<% cwStr(G_CON_IMG_BTN_PREVIEW_KOUKAI_DATA) %>" name="imgPreview_KoukaiData" class="img_button" alt="公開中データ" title="公開中データ" onclick="asDataCheck_TCR120(this.name, <%cwStr(vIdx) %>)" />
                <%  End If %>
                <%End If %>
            </td>
        </tr>
        </table>
    </td>
    <%End If%>
    <%If apblnIsDisplay_OpenTCF100Button Then %>
    <%'変更履歴 %>
    <td class="cell_field cell_center" nowrap>
        <img src="<% cwStr(G_CON_IMG_BTN_SHOW_HISTORY) %>" name="imgOpenTCF100" class="img_button <%cwStr(cfIIf(afGetShowDisplayButtonFlg(xlngRirekiCount),""," img_nodisp")) %>" alt="履歴" title="履歴" onclick="afOpenPopup_TCF100(<%cwStr(vIdx) %>)"/>
    </td>
    <%End If%>
    <%If apblnIsDisplay_UpdateDatetime Then %>
    <%'調理工程表更新日時 %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_KOUTEIHYO_UPDATE_DATETIME, vIdx)) %>
    </td>
    <%End If%>
    <%If apblnIsDisplay_LatestKoukaiDatetime Then %>
    <%'最終公開日時日時 %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_LATEST_KOUKAI_DATETIME, vIdx)) %>
    </td>
    <%End If%>
    <%If apblnIsTenpo Then %>
    <%'前回公開日時日時 %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_PREV_KOUKAI_DATETIME, vIdx)) %>
    </td>
    <%End If%>
    <%If apblnIsDisplay_MenuNewOldKubun Then %>
    <%'新区分 %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(afGetMenuNewOldKubunLabel(xlngMenuNewOldKubun)) %>
    </td>
    <%End If%>
    <%If apblnIsDisplay_StartDate Then %>
    <%'ﾒﾆｭｰ開始日/半製品開始日 %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(afFormatStartDate(cfTryCStr(apMeisaiDBResult.RecordTbl(IDX_MENU_START_DATE, vIdx)))) %>
    </td>
    <%End If%>
    <%If apblnIsDisplay_SelectedLayout Then %>
    <%'選択レイアウト %>
    <td class="cell_field cell_center" nowrap>
        <% cwStr(apMeisaiDBResult.RecordTbl(IDX_SELECTED_LAYOUT_NAME, vIdx)) %>
    </td>
    <%End If%>

</tr>
<%    
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub

'******
'*----- 明細部の表示内容判断系関数群
'******
Function afGetGyotaiChouriKouteihyoExistLabel(ByVal vblnExistGyotaiKouteihyoFlg)
'************************************************************************
'*  関数名      : Function afGetGyotaiChouriKouteihyoExistLabel
'*  機能概要    : 業態メニューの調理工程表のラベルを取得
'*  引数        : ByVal vblnExistGyotaiKouteihyoFlg : 業態メニューの調理工程表が存在するか否か
'*  戻り値      : 業態メニューの調理工程表有無のラベル
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xLabel
    
    xLabel = ""

    If vblnExistGyotaiKouteihyoFlg Then
        xLabel = "有"
    End If
    
    
    afGetGyotaiChouriKouteihyoExistLabel = xLabel

End Function

Function afGetCreateStatusLabel(ByVal vlngCreateStatus)
'************************************************************************
'*  関数名      : Function afGetCreateStatusLabel
'*  機能概要    : 作成ステータスのラベルを取得
'*  引数        : ByVal vlngCreateStatus : 作成ステータス
'*  戻り値      : 作成ステータスのラベル
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xLabel
    
    xLabel = ""

    Select Case vlngCreateStatus
    Case P_CON_CREATE_STATUS_NOT_CREATED
        xLabel = "未作成"
    Case P_CON_CREATE_STATUS_TEMP_CREATED
        xLabel = "一時保存"
    Case P_CON_CREATE_STATUS_CREATED
        xLabel = "作成完了"
    Case P_CON_CREATE_STATUS_CREATED_EXIST_TEMP
        xLabel = "作成完了（一時保存データ有）"
    End Select
    
    afGetCreateStatusLabel = xLabel

End Function

Function afGetKoukaiStatusLabel(ByVal vlngCreateStatus, ByVal vlngKoukaiStatus, ByVal vblnExistHikoukaiTenpoFlg)
'************************************************************************
'*  関数名      : Function afGetKoukaiStatusLabel
'*  機能概要    : 公開ステータスのラベルを取得
'*  引数        : ByVal vlngCreateStatus : 作成ステータス
'*              : ByVal vlngKoukaiStatus : 公開ステータス
'*              : ByVal vblnExistHikoukaiTenpoFlg : 非公開店舗が存在するか否か
'*  戻り値      : 公開ステータスのラベル
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xLabel
    
    xLabel = ""

    Select Case vlngCreateStatus
    Case P_CON_CREATE_STATUS_NOT_CREATED, P_CON_CREATE_STATUS_TEMP_CREATED
        '未作成, 一時保存⇒"空白"
        afGetKoukaiStatusLabel = xLabel
        Exit Function
    End Select

    Select Case vlngKoukaiStatus
    Case P_CON_KOUKAI_STATUS_MIKOUKAI
        xLabel = "未公開"
    Case P_CON_KOUKAI_STATUS_KOUKAI
        If vblnExistHikoukaiTenpoFlg Then
            xLabel = "一部非公開"
        Else
            xLabel = "公開中"
        End If
    Case P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST
        If vblnExistHikoukaiTenpoFlg Then
            xLabel = "一部非公開（最新未公開データ有）"
        Else
            xLabel = "公開中（最新未公開データ有）"
        End If
    Case P_CON_KOUKAI_STATUS_STOP_KOUKAI_EXIST_LATEST
        xLabel = "公開停止（最新未公開データ有）"
    Case P_CON_KOUKAI_STATUS_STOP_KOUKAI
        xLabel = "公開停止"
    End Select
    
    afGetKoukaiStatusLabel = xLabel

End Function

Function afGetMenuNewOldKubunLabel(ByVal vlngMenuNewOldKubun)
'************************************************************************
'*  関数名      : Function afGetMenuNewOldKubunLabel
'*  機能概要    : 新旧区分のラベルを取得
'*  引数        : ByVal vlngMenuNewOldKubun : 新旧区分
'*  戻り値      : 新旧区分のラベル
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xLabel
    
    xLabel = ""

    If vlngMenuNewOldKubun = P_CON_NEWOLD_KBN_NEW Then
        xLabel = "新"
    End If
    
    afGetMenuNewOldKubunLabel = xLabel

End Function

Function afFormatStartDate(ByVal vstrStartDate)
'************************************************************************
'*  関数名      : Function afFormatStartDate
'*  機能概要    : ﾒﾆｭｰ開始日／半製品開始日のラベルを取得
'*  引数        : ByVal vstrStartDate : 開始日
'*  戻り値      : 表示用に整形した開始日
'*  備考        : "0000/00/00"は非表示とする
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    Dim xLabel

    If vstrStartDate = "0000/00/00" Then
        xLabel = ""
    Else
        xLabel = vstrStartDate
    End If
    
    afFormatStartDate = xLabel

End Function

Function afGetNotCreatedFlg(ByVal vlngCreateStatus)
'************************************************************************
'*  関数名      : Function afGetNotCreatedFlg
'*  機能概要    : 未作成かを判断
'*  引数        : ByVal vlngCreateStatus : 作成ステータス
'*  戻り値      : True：未作成 False：未作成ではない（一時保存有 or 作成完了）
'*  備考        : 操作（調理工程表作成）部の表示判断に使用
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    
    If vlngCreateStatus = P_CON_CREATE_STATUS_NOT_CREATED Then
        afGetNotCreatedFlg = True
    Else
        afGetNotCreatedFlg = False
    End If

End Function

Function afGetCreateCompleteFlg(ByVal vlngCreateStatus)
'************************************************************************
'*  関数名      : Function afGetCreateCompleteFlg
'*  機能概要    : 作成完了かを判断
'*  引数        : ByVal vlngCreateStatus : 作成ステータス
'*  戻り値      : True：作成完了 False：作成未完了
'*  備考        : 公開設定部と工程表出力部の表示判断に使用
'*              : 作成完了していれば公開、工程表出力が可能
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    
    Select Case vlngCreateStatus
    Case P_CON_CREATE_STATUS_NOT_CREATED,P_CON_CREATE_STATUS_TEMP_CREATED
        '未作成,一時保存 ⇒作成未完了
        afGetCreateCompleteFlg = False
    Case Else
        '作成完了,作成完了（一時保存データ有）⇒作成完了
        afGetCreateCompleteFlg = True
    End Select

End Function

Function afGetKoukaiButtonKubun(ByVal vlngCreateStatus, ByVal vlngKoukaiStatus)
'************************************************************************
'*  関数名      : Function afGetKoukaiButtonKubun
'*  機能概要    : 公開ボタンのボタン区分を取得
'*  引数        : ByVal vlngCreateStatus : 作成ステータス
'*              : ByVal vlngKoukaiStatus : 公開ステータス
'*  戻り値      : 公開ボタンのName(1：公開開始 2：最新データ公開 0：非表示)
'*  備考        : チェックボックスのclass名にも利用する。
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    afGetKoukaiButtonKubun = 0

    '作成ステータスより表示内容を判断
    Select Case vlngCreateStatus
    Case P_CON_CREATE_STATUS_NOT_CREATED,P_CON_CREATE_STATUS_TEMP_CREATED
        '未作成,一時保存 ⇒ボタン非表示
        Exit Function
    End Select

    '公開ステータスより表示内容を判断
    '作成完了,作成完了（一時保存データ有）⇒公開ステータスより表示内容を判断
    Select Case vlngKoukaiStatus
    Case P_CON_KOUKAI_STATUS_MIKOUKAI
        '【未公開】
        '⇒『公開開始』ボタンを表示
        afGetKoukaiButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_START
    Case P_CON_KOUKAI_STATUS_KOUKAI
        '【公開中】
        '⇒ボタン非表示
        
    Case P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST
        '【公開中（最新未公開データ有）】
        '⇒『最新データを公開』ボタンを表示
        afGetKoukaiButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA
    Case P_CON_KOUKAI_STATUS_STOP_KOUKAI_EXIST_LATEST
        '【公開停止（最新未公開データ有）】
        '⇒『最新データを公開』ボタンを表示
        afGetKoukaiButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA
    Case P_CON_KOUKAI_STATUS_STOP_KOUKAI
        '【公開停止】
        '⇒ボタン非表示
        
    End Select



End Function

Function afGetStopResumeButtonKubun(ByVal vlngCreateStatus, ByVal vlngKoukaiStatus)
'************************************************************************
'*  関数名      : Function afGetStopResumeButtonKubun
'*  機能概要    : 公開停止、公開再開ボタン区分を取得
'*  引数        : ByVal vlngCreateStatus : 作成ステータス
'*              : ByVal vlngKoukaiStatus : 公開ステータス
'*  戻り値      : 公開ボタンのName(3：公開再開 4：公開停止 0：非表示)
'*  備考        : チェックボックスのclass名にも利用するので"imgExecute"は省略。
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    afGetStopResumeButtonKubun = 0

    '作成ステータスより表示内容を判断
    Select Case vlngCreateStatus
    Case P_CON_CREATE_STATUS_NOT_CREATED,P_CON_CREATE_STATUS_TEMP_CREATED
        '未作成,一時保存 ⇒ボタン非表示
        Exit Function
    End Select

    '公開ステータスより表示内容を判断
    '作成完了,作成完了（一時保存データ有）⇒公開ステータスより表示内容を判断
    Select Case vlngKoukaiStatus
    Case P_CON_KOUKAI_STATUS_MIKOUKAI
        '【未公開】
        '⇒ボタン非表示
        
    Case P_CON_KOUKAI_STATUS_KOUKAI
        '【公開中】
        '⇒『公開停止』ボタンを表示
        afGetStopResumeButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP
    Case P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST
        '【公開中（最新未公開データ有）】
        '⇒『公開停止』ボタンを表示
        afGetStopResumeButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP
    Case P_CON_KOUKAI_STATUS_STOP_KOUKAI_EXIST_LATEST
        '【公開停止（最新未公開データ有）】
        '⇒『公開再開』ボタンを表示
        afGetStopResumeButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME
    Case P_CON_KOUKAI_STATUS_STOP_KOUKAI
        '【公開停止】
        '⇒『公開再開』ボタンを表示
        afGetStopResumeButtonKubun = P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME
    End Select



End Function

Function afGetIsKoukaiFlg(ByVal vlngKoukaiStatus)
'************************************************************************
'*  関数名      : Function afGetIsKoukaiFlg
'*  機能概要    : 公開中かを判断
'*  引数        : ByVal vlngKoukaiStatus : 公開ステータス
'*  戻り値      : True：公開中 False：公開中ではない（未公開 or 公開停止）
'*  備考        : 工程表出力部の表示判断に使用
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    
    afGetIsKoukaiFlg = False

    Select Case vlngKoukaiStatus
    Case P_CON_KOUKAI_STATUS_KOUKAI, P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST
        '公開中,公開中（最新未公開データ有）
        afGetIsKoukaiFlg = True
    End Select

End Function


Function afGetShowDisplayButtonFlg(ByVal vlngRirekiCount)
'************************************************************************
'*  関数名      : Function afGetShowDisplayButtonFlg
'*  機能概要    : 『履歴』ボタン表示判断
'*  引数        : ByVal vlngRirekiCount : 履歴数
'*  戻り値      : True：履歴ボタンを表示する False：履歴ボタンを表示しない
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************

    If vlngRirekiCount > 1 Then
        afGetShowDisplayButtonFlg = True
    Else
        afGetShowDisplayButtonFlg = False
    End If

End Function
%>

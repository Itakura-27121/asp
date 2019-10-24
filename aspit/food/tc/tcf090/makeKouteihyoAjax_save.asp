<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_save.asp
'*  機能概要    : 調理工程表の保存処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    Dim apdicUseFileId      '使用したファイルIDを保持するDictionary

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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    
    apstrBaseKouteihyoId    = apRequestDataMap.GetStrNullToDefault("kouteihyoid", "0")
    aplngBaseLayoutCode     = apRequestDataMap.GetLng("layoutcode", 0)
    apstrCopyKouteihyoId    = apRequestDataMap.GetStrNullToDefault("copykouteihyoid", "0")

    aplngBaseKigyoCode      = apRequestDataMap.GetLng("kigyocode", 0)
    aplngBaseGyotaiCode     = apRequestDataMap.GetLng("gyotaicode", 0)
    aplngBaseTenpoCode      = apRequestDataMap.GetLng("tenpocode", 0)
    aplngBaseMenuKubun      = apRequestDataMap.GetLng("menukubun", 0)
    apstrBaseMenuCode       = apRequestDataMap.GetStrNullToDefault("menucode", "0")
    aplngBaseNewOldKubun    = apRequestDataMap.GetLng("newoldkubun", 0)
    aplngBaseRecipeKubun    = apRequestDataMap.GetLng("recipekubun", 0)
    aplngBaseSubMenuCode    = apRequestDataMap.GetLng("submenukubun", 0)

    '工程区分の取得
    If aplngBaseTenpoCode <> 0 Then
        aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_TENPO
    Else
        If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then    
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN
        Else
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_GYOTAI
        End If
    End If
    apstrWorkCreateDate     = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrUpdateDate         = cfSetDatetime()

    'コマンド部実行タイプ
    apstrSourceCommandName  = apRequestDataMap.GetStrNullToDefault("commandname", "")

    aplngResultCode      = G_CON_RESULT_CODE_NG

    'ファイルID取得のDictionaryを作っておく
    Set apdicUseFileId = CreateObject("Scripting.Dictionary")
    
    Call csCollectOperationLog("調理工程表：作成")
    
    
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
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------------
    'レイアウト詳細の取得（apLayoutDetail）
    '--------------------------------------------------------
    If aplngBaseLayoutCode <> 0 Then
        If (Not afGetLayoutDetailJoin(aplngBaseLayoutCode)) Then
            Exit Function
        End If
    End If    
    
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
    afMainTransLogic = False

    '--------------------------------------------------------
    ' 調理工程表の存在確認（他ユーザーから消されてる場合あり）
    '--------------------------------------------------------
    If apstrBaseKouteihyoId <> "0" Then
        If Not(afGetStandard_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
            If (apDBResult_Standard_ChouriKouteihyo.Code = SQL_DATA_NONE) Then
                'ない場合は削除済みステータスで終了
                aplngResultCode = P_CON_RESULT_CODE_SAVE_DELETED
                Exit Function
            Else
                Exit Function
            End If
        End If
    End If

    '--------------------------------------------------------
    ' 調理工程表ID採番（必要があれば）
    '--------------------------------------------------------
    If apstrBaseKouteihyoId = "0" And apstrSourceCommandName <> "imgCmdPreview" Then
        '同一データに対してすでに調理工程表IDがふられている場合はその調理工程表IDを取得する
        If (Not afSelectSameUniqueKeyStandardKoutei(apstrBaseKouteihyoId)) Then
            Exit Function
        End If
        '調理工程表ID採番（INSERT,SELECT）
        If apstrBaseKouteihyoId = "0" Then
            If (Not afInsertAndSelectToStandardKouteiSaiban(apstrBaseKouteihyoId)) Then
                Exit Function
            End If
        End If
    End If

    '--------------------------------------------------------
    'レイアウトに存在する表示内容IDを元に画面の入力情報を取得
    '--------------------------------------------------------
    '「更新日付」の設定有無を判断するため、「調理工程表ID」の採番を通してから実施する
    If aplngBaseLayoutCode <> 0 Then
        Call asGetGamenInputValues()
    End If
    
    '--------------------------------------------------------
    ' 画像の実ID取得
    '--------------------------------------------------------
    If (Not afComplement_MenuImage()) Then
        aplngResultCode = P_CON_RESULT_CODE_SAVE_IMAGE_ERROR
        Exit Function
    End If

    If (Not afComplement_KouteiImage()) Then
        aplngResultCode = P_CON_RESULT_CODE_SAVE_IMAGE_ERROR
        Exit Function
    End If

    '--------------------------------------------------------
    ' 不要調理工程の削除（画像、手順とも登録なしの場合は削除する）
    '--------------------------------------------------------
    Call asDeleteNoUseKoutei()

    '--------------------------------------------------------
    ' WORKテーブルへの登録（共通）
    '--------------------------------------------------------
    'ヘッダ
    If (Not afInsertToWorkKoutei()) Then
        Exit Function
    End If
    '詳細
    If (Not afInsertToWorkDetail()) Then
        Exit Function
    End If
    'R09（調理工程）の枝番振り直し
    If (Not afUpdateR09Edaban()) Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' WORK→実テーブルへのデータ移動
    '--------------------------------------------------------

    '作成完了、一時保存、プレビューそれぞれの処理
    Select Case apstrSourceCommandName
        Case "imgCmdCreate"
            '＊＊作成完了処理
            '一時保存の削除（ヘッダ、詳細）
            If (Not afDeleteTemporaryKoutei(apstrBaseKouteihyoId)) Then
                Exit Function
            End If
            If (Not afDeleteTemporaryDetail(apstrBaseKouteihyoId)) Then
                Exit Function
            End If

            '公開ステータス取得（更新時に必要）
            If (Not afGetStandard_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
                Exit Function
            End If
            Call asSetKoukaiStatus()

            'ヘッダ作成（UPDATE）※MEMO：MERGEの代わりに実施
            If (Not afUpdateStandardKouteiFromWork()) Then
                Exit Function
            End If

            '登録データ（DELETE-INSERT）
            If (Not afDeleteStandardKouteiDetailFromWork()) Then
                Exit Function
            End If
            If (Not afInsertStandardKouteiDetailFromWork()) Then
                Exit Function
            End If
            '過去データ（帳票項目IDを""に更新）（UPDATE）
            If (Not afUpdateStandardKouteiDetailOldData()) Then
                Exit Function
            End If

            aplngResultCode = P_CON_RESULT_CODE_SAVE_STANDARD_OK

        Case "imgCmdTemporary"
            '＊＊一時保存処理
            'ヘッダ（DELETE-INSERT）
            If (Not afDeleteTemporaryKoutei(apstrBaseKouteihyoId)) Then
                Exit Function
            End If
            If (Not afInsertTemporaryKouteiFromWork()) Then
                Exit Function
            End If
            '登録データ（DELETE-INSERT）
            If (Not afDeleteTemporaryKouteiDetailFromWork()) Then
                Exit Function
            End If
            If (Not afInsertTemporaryKouteiDetailFromWork()) Then
                Exit Function
            End If
            '過去データ（帳票項目IDを""に更新）（UPDATE）
            If (Not afUpdateTemporaryKouteiDetailOldData()) Then
                Exit Function
            End If

            aplngResultCode = P_CON_RESULT_CODE_SAVE_TEMPORARY_OK

        Case "imgCmdPreview"
            '＊＊プレビュー処理
            'プレビューは、DB更新は共通の「WC_・・・」のみでOK
            aplngResultCode = P_CON_RESULT_CODE_SAVE_PREVIEW_OK

    End Select
    
    afMainTransLogic = True
    
End Function


Function afInsertToWorkKoutei()
'************************************************************************
'*  関数名      : Function afInsertToWorkKoutei
'*  機能概要    : WC_調理工程表への登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertToWorkKoutei = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_調理工程表] ( "
    xSql = xSql & "    SESSIONID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , 調理工程表ID "
    xSql = xSql & "  , 調理工程区分 "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 業態CD "
    xSql = xSql & "  , 店舗CD "
    xSql = xSql & "  , ﾒﾆｭｰ区分 "
    xSql = xSql & "  , ﾒﾆｭｰCD "
    xSql = xSql & "  , 新旧区分 "
    xSql = xSql & "  , ﾚｼﾋﾟ区分 "
    xSql = xSql & "  , ｻﾌﾞﾒﾆｭｰCD "
    xSql = xSql & "  , 選択レイアウトCD "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "  ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseKouteiKubun, 1, 0)              '調理工程区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)                '企業CD, numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)               '業態CD, numeric(4, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)                '店舗CD, numeric(4, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseMenuKubun, 1, 0)                'ﾒﾆｭｰ区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)                   'ﾒﾆｭｰCD, varchar(20)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseNewOldKubun, 1, 0)              '新旧区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseRecipeKubun, 1, 0)              'ﾚｼﾋﾟ区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseSubMenuCode, 8, 0)              'ｻﾌﾞﾒﾆｭｰCD, numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseLayoutCode, 8, 0)               '選択レイアウトCD, numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)
    xSql = xSql & ") "
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertToWorkKoutei(makeKouteihyoAjax_save.asp)")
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
    
    afInsertToWorkKoutei = True
    
End Function

Function afInsertToWorkDetail()
'************************************************************************
'*  関数名      : Function afInsertToWorkDetail
'*  機能概要    : WC_調理工程表詳細への登録（通常、枝番0のもののみ）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Const X_CON_RECIPE_PREFIX   = "R06"
    Const X_CON_KOUTEI_PREFIX   = "R09"
    Const X_CON_ALLERGEN_PREFIX = "R11"

    Dim xSql
    Dim xSqlValues
    Dim xParameterList
    Dim xRcdCount
    Dim xstrKey
    Dim xstrNowDateTime
    Dim xDBResult
    Dim xblnAfterSecond
    Dim xblnRemainInsertData
    Dim xlngParameterCounter
    
    afInsertToWorkDetail = False

    Set xParameterList = New ParameterList

    'MEMO：パラメタ数上限2100を超える可能性があるので、INSERTを分割して実施する

    '●●１．レシピと調理工程を除いたもの
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_調理工程表詳細] ( "
    xSql = xSql & "    SESSIONID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , 調理工程表ID "
    xSql = xSql & "  , 表示内容ID "
    xSql = xSql & "  , 帳票項目ID "
    xSql = xSql & "  , 枝番 "
    xSql = xSql & "  , 帳票項目名 "
    xSql = xSql & "  , 入力値 "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & ") "

    xblnRemainInsertData = False
    xSql = xSql & "VALUES "
    For Each xstrKey In apDicInputValues
        Select Case Mid(xstrKey, 1, 3)
            Case X_CON_RECIPE_PREFIX
                'レシピ：読み飛ばし
            Case X_CON_KOUTEI_PREFIX
                '調理工程：読み飛ばし
            Case Else
                'レシピ、調理工程以外
                If xblnRemainInsertData Then
                    xSql = xSql & ", "
                End If
                xSql = xSql & "(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
                Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
                Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
                Select Case Mid(xstrKey, 1, 3)
                    Case X_CON_ALLERGEN_PREFIX
                        'アレルゲン
                        Select Case  Mid(xstrKey, 1, 7)
                            Case "R11_A00", "R11_N00"
                                Call xParameterList.AddVarchar(xstrKey, 8)                             '表示内容ID, varchar(8)
                                Call xParameterList.AddVarchar(apDicChohyoKoumokuId.Item(xstrKey), 7)  '帳票項目ID, varchar(7)
                            Case Else
                                Call xParameterList.AddVarchar(apDicChohyoKoumokuId.Item(xstrKey), 8)  '表示内容ID, varchar(8)
                                Call xParameterList.AddVarchar(apDicChohyoKoumokuId.Item(xstrKey), 7)  '帳票項目ID, varchar(7)
                        End Select
                    Case Else
                        'アレルゲン以外（レシピ、調理工程は事前に除外済み）
                        Call xParameterList.AddVarchar(xstrKey, 8)                             '表示内容ID, varchar(8)
                        Call xParameterList.AddVarchar(apDicChohyoKoumokuId.Item(xstrKey), 7)  '帳票項目ID, varchar(7)
                End Select 
                Call xParameterList.AddNumeric(0, 4, 0)                                 '枝番, numeric(4, 0)
                Call xParameterList.AddVarchar("", 50)                                  '帳票項目名, varchar(50)
                Call xParameterList.AddVarchar(apDicInputValues.Item(xstrKey), 720)     '入力値, varchar(720)
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
                Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)

                xblnRemainInsertData = True     '2回目以降フラグのセット

        End Select

    Next

    Call csWriteDebugLog("afInsertToWorkDetail(makeKouteihyoAjax_save.asp)", "WC_調理工程表詳細の保存（１．レシピと調理工程以外）")
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertToWorkDetail(makeKouteihyoAjax_save.asp)")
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

    '●●２．レシピ
    xblnRemainInsertData = False
    xlngParameterCounter = 0
    For Each xstrKey In apDicInputValues
        Select Case Mid(xstrKey, 1, 3)
            Case X_CON_RECIPE_PREFIX
                'レシピ
                If Not xblnRemainInsertData Then
                    xSql = ""
                    xSql = xSql & "INSERT INTO [WC_調理工程表詳細] ( "
                    xSql = xSql & "    SESSIONID "
                    xSql = xSql & "  , 作成日時 "
                    xSql = xSql & "  , サーバー名 "
                    xSql = xSql & "  , 調理工程表ID "
                    xSql = xSql & "  , 表示内容ID "
                    xSql = xSql & "  , 帳票項目ID "
                    xSql = xSql & "  , 枝番 "
                    xSql = xSql & "  , 帳票項目名 "
                    xSql = xSql & "  , 入力値 "
                    xSql = xSql & "  , ﾕｰｻﾞID "
                    xSql = xSql & "  , 更新日付 "
                    xSql = xSql & ") "
                    xSql = xSql & "VALUES "
                End If

                If xblnRemainInsertData Then
                    xSql = xSql & ", "
                End If
                xSql = xSql & "(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
                Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
                Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
                Call xParameterList.AddVarchar(Mid(xstrKey, 1, 7), 8)                   '表示内容ID, varchar(8)
                Call xParameterList.AddVarchar(apDicChohyoKoumokuId.Item(xstrKey), 7)   '帳票項目ID, varchar(7)
                Call xParameterList.AddNumeric(Mid(xstrKey, InstrRev(xstrKey, "_") + 1), 4, 0)      '枝番, numeric(4, 0)
                Call xParameterList.AddVarchar("", 50)                                  '帳票項目名, varchar(50)
                Call xParameterList.AddVarchar(apDicInputValues.Item(xstrKey), 720)     '入力値, varchar(720)
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
                Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)

                xblnRemainInsertData = True                         'INSERT対象データ有りセット
                xlngParameterCounter = xlngParameterCounter + 11    'パラメタ数カウント
            Case Else
                'レシピ以外読み飛ばし
        End Select
        
        '上限パラメタ数「2100」を超える前にINSERT実施
        If (xlngParameterCounter > 2000) Then
            Call csWriteDebugLog("afInsertToWorkDetail(makeKouteihyoAjax_save.asp)", "WC_調理工程表詳細の保存（２－１．レシピの２０００超え時）")
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertToWorkDetail(makeKouteihyoAjax_save.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                '実行後、クリア
                xSql = ""
                xParameterList.Clear()
                xlngParameterCounter = 0
                xblnRemainInsertData = False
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
        End If
    Next
    If xblnRemainInsertData Then
        'INSERT対象が残存していれば、INSERT実施
        Call csWriteDebugLog("afInsertToWorkDetail(makeKouteihyoAjax_save.asp)", "WC_調理工程表詳細の保存（２－２．レシピ）")
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertToWorkDetail(makeKouteihyoAjax_save.asp)")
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

    End If

    xParameterList.Clear()

    '●●３．調理工程（※調理工程の可能設定数によってはパラメタが2100を超える可能性があるため、一応2100対応（ほぼありえない））
    xblnRemainInsertData = False
    xlngParameterCounter = 0

    For Each xstrKey In apDicInputValues
        Select Case Mid(xstrKey, 1, 3)
            Case X_CON_KOUTEI_PREFIX
                '調理工程
                '枝番整理（１～詰めて連番を入れる）

                If Not xblnRemainInsertData Then
                    xSql = ""
                    xSql = xSql & "INSERT INTO [WC_調理工程表詳細] ( "
                    xSql = xSql & "    SESSIONID "
                    xSql = xSql & "  , 作成日時 "
                    xSql = xSql & "  , サーバー名 "
                    xSql = xSql & "  , 調理工程表ID "
                    xSql = xSql & "  , 表示内容ID "
                    xSql = xSql & "  , 帳票項目ID "
                    xSql = xSql & "  , 枝番 "
                    xSql = xSql & "  , 帳票項目名 "
                    xSql = xSql & "  , 入力値 "
                    xSql = xSql & "  , ﾕｰｻﾞID "
                    xSql = xSql & "  , 更新日付 "
                    xSql = xSql & ") "
                    xSql = xSql & "VALUES "
                End If

                If xblnRemainInsertData Then
                    xSql = xSql & ", "
                End If
                xSql = xSql & "(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"
                Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
                Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
                Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
                Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
                Call xParameterList.AddVarchar(Mid(xstrKey, 1, 7), 8)                   '表示内容ID, varchar(8)
                Call xParameterList.AddVarchar(apDicChohyoKoumokuId.Item(xstrKey), 7)   '帳票項目ID, varchar(7)
                Call xParameterList.AddNumeric(Mid(xstrKey, InstrRev(xstrKey, "_") + 1), 4, 0)      '枝番, numeric(4, 0)
                Call xParameterList.AddVarchar("", 50)                                  '帳票項目名, varchar(50)
                Call xParameterList.AddVarchar(apDicInputValues.Item(xstrKey), 720)     '入力値, varchar(720)
                Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
                Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)

                xblnRemainInsertData = True                         'INSERT対象データ有りセット
                xlngParameterCounter = xlngParameterCounter + 11    'パラメタ数カウント

            Case Else
                '調理工程以外読み飛ばし
        End Select
        
        '上限パラメタ数「2100」を超える前にINSERT実施
        If (xlngParameterCounter > 2000) Then
            Call csWriteDebugLog("afInsertToWorkDetail(makeKouteihyoAjax_save.asp)", "WC_調理工程表詳細の保存（３－１．調理工程の２０００超え時）")
            Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertToWorkDetail(makeKouteihyoAjax_save.asp)")
            Select Case xDBResult.Code
            Case SQL_SUCCESS
                '実行後、クリア
                xSql = ""
                xParameterList.Clear()
                xlngParameterCounter = 0
                xblnRemainInsertData = False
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
        End If
    Next
    If xblnRemainInsertData Then
        'INSERT対象が残存していれば、INSERT実施
        Call csWriteDebugLog("afInsertToWorkDetail(makeKouteihyoAjax_save.asp)", "WC_調理工程表詳細の保存（３－２．調理工程）")
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertToWorkDetail(makeKouteihyoAjax_save.asp)")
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

    End If

    '後処理
    Set xParameterList = Nothing
    afInsertToWorkDetail = True
    
End Function

Function afUpdateR09Edaban()
'************************************************************************
'*  関数名      : Function afUpdateR09Edaban
'*  機能概要    : WC_調理工程表詳細の「R09_XXX（調理工程）」項目の枝番を１から振り直し
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateR09Edaban = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""

    xSql = xSql & "UPDATE WC_調理工程表詳細 "
    xSql = xSql & " SET WC_調理工程表詳細.枝番 = TBL_NUM.新枝番 "
    xSql = xSql & "FROM ( "
    xSql = xSql & " SELECT "
    xSql = xSql & "  表示内容ID "
    xSql = xSql & "  , 枝番 "
    xSql = xSql & "  , ROW_NUMBER() OVER(PARTITION BY 表示内容ID ORDER BY 表示内容ID ASC, 枝番 ASC) AS 新枝番 "
    xSql = xSql & " FROM WC_調理工程表詳細"
    xSql = xSql & " WHERE "
    xSql = xSql & "      WC_調理工程表詳細.SESSIONID  = ? "
    xSql = xSql & "  AND WC_調理工程表詳細.作成日時   = ? "
    xSql = xSql & "  AND WC_調理工程表詳細.サーバー名 = ? "
    xSql = xSql & "  AND WC_調理工程表詳細.表示内容ID LIKE 'R09_%' "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & ") TBL_NUM "
    xSql = xSql & "WHERE "
    xSql = xSql & "      WC_調理工程表詳細.SESSIONID  = ? "
    xSql = xSql & "  AND WC_調理工程表詳細.作成日時   = ? "
    xSql = xSql & "  AND WC_調理工程表詳細.サーバー名 = ? "
    xSql = xSql & "  AND WC_調理工程表詳細.表示内容ID LIKE 'R09_%' "
    xSql = xSql & "  AND WC_調理工程表詳細.表示内容ID = TBL_NUM.表示内容ID "
    xSql = xSql & "  AND WC_調理工程表詳細.枝番       = TBL_NUM.枝番 "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateR09Edaban(makeKouteihyoAjax_save.asp)")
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
    
    afUpdateR09Edaban = True

End Function

Function afSelectSameUniqueKeyStandardKoutei(ByRef rstrBaseKouteihyoId)
'************************************************************************
'*  関数名      : Function afSelectSameUniqueKeyStandardKoutei
'*  機能概要    : C_調理工程表に同一キーデータがある場合の工程表ID取得
'*  引数        : rstrBaseKouteihyoId：取得した調理工程表ID（Out）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSelectSameUniqueKeyStandardKoutei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "   [調理工程表ID] "
    xSql = xSql & " FROM [C_調理工程表] WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   [企業CD]        = ?"
    xSql = xSql & "   AND [業態CD]    = ?"
    xSql = xSql & "   AND [店舗CD]    = ?"
    xSql = xSql & "   AND [ﾒﾆｭｰ区分]  = ?"
    xSql = xSql & "   AND [ﾒﾆｭｰCD]    = ?"
    xSql = xSql & "   AND [新旧区分]  = ?"
    xSql = xSql & "   AND [ﾚｼﾋﾟ区分]  = ?"
    xSql = xSql & "   AND [ｻﾌﾞﾒﾆｭｰCD] = ?"
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)                '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)               '業態CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)                '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngBaseMenuKubun, 1, 0)                'ﾒﾆｭｰ区分, numeric(1, 0)
    Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)                   'ﾒﾆｭｰCD, varchar(20)
    Call xParameterList.AddNumeric(aplngBaseNewOldKubun, 1, 0)              '新旧区分, numeric(1, 0)
    Call xParameterList.AddNumeric(aplngBaseRecipeKubun, 1, 0)              'ﾚｼﾋﾟ区分, numeric(1, 0)
    Call xParameterList.AddNumeric(aplngBaseSubMenuCode, 8, 0)              'ｻﾌﾞﾒﾆｭｰCD, numeric(8, 0)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afSelectSameUniqueKeyStandardKoutei(makeKouteihyoAjax_save.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afSelectSameUniqueKeyStandardKoutei = True
        rstrBaseKouteihyoId = CLng(xDBResult.RecordTbl(0, 0))
    Case SQL_DATA_NONE
        'NOTFOUND時は正常終了
        Call csOutputLogDebug("afSelectSameUniqueKeyStandardKoutei(makeKouteihyoAjax_save.asp)", "C_調理工程表【NOTFOUND】", agblnDebugMode)
        afSelectSameUniqueKeyStandardKoutei = True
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

Function afInsertAndSelectToStandardKouteiSaiban(ByRef rstrBaseKouteihyoId)
'************************************************************************
'*  関数名      : Function afInsertAndSelectToStandardKouteiSaiban
'*  機能概要    : C_調理工程表への登録（採番用）
'*  引数        : rstrBaseKouteihyoId：採番した調理工程表ID（Out）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertAndSelectToStandardKouteiSaiban = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [C_調理工程表] "
    xSql = xSql & "( "
    xSql = xSql & "   調理工程区分 "
    xSql = xSql & "  ,公開ステータス "
    xSql = xSql & "  ,企業CD "
    xSql = xSql & "  ,業態CD "
    xSql = xSql & "  ,店舗CD "
    xSql = xSql & "  ,ﾒﾆｭｰ区分 "
    xSql = xSql & "  ,ﾒﾆｭｰCD "
    xSql = xSql & "  ,新旧区分 "
    xSql = xSql & "  ,ﾚｼﾋﾟ区分 "
    xSql = xSql & "  ,ｻﾌﾞﾒﾆｭｰCD "
    xSql = xSql & "  ,選択レイアウトCD "
    xSql = xSql & "  ,ﾕｰｻﾞID "
    xSql = xSql & "  ,更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "  ? "
    Call xParameterList.AddNumeric(aplngBaseKouteiKubun, 1, 0)              '調理工程区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(P_CON_KOUKAISTATUS_NON, 1, 0)            '公開ステータス, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)                '企業CD, numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)               '業態CD, numeric(4, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)                '店舗CD, numeric(4, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseMenuKubun, 1, 0)                'ﾒﾆｭｰ区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)                   'ﾒﾆｭｰCD, varchar(20)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseNewOldKubun, 1, 0)              '新旧区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseRecipeKubun, 1, 0)              'ﾚｼﾋﾟ区分, numeric(1, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseSubMenuCode, 8, 0)              'ｻﾌﾞﾒﾆｭｰCD, numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddNumeric(aplngBaseLayoutCode, 8, 0)               '選択レイアウトCD, numeric(8, 0)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & " ,? "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)

    xSql = xSql & ") "
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertAndSelectToStandardKouteiSaiban(makeKouteihyoAjax_save.asp)")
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
    
    '採番
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " @@IDENTITY"
    xSql = xSql & " FROM [C_調理工程表]"
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afInsertAndSelectToStandardKouteiSaiban(makeKouteihyoAjax_save.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rstrBaseKouteihyoId = CStr(xDBResult.FirstData)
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

    Set xParameterList = Nothing

    afInsertAndSelectToStandardKouteiSaiban = True
    
End Function


Function afComplement_MenuImage()
'************************************************************************
'*  関数名      : Function afComplement_MenuImage
'*  機能概要    : 画像（メニュー）の補完処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    afComplement_MenuImage = False

    '表示内容IDがある場合は、処理続行
    'フォルダ名、ファイル名、ファイルID取得
    Dim xstrId
    Dim xstrWorkFolderName
    Dim xstrWorkFileName
    Dim xstrFileId
    Dim xstrTargetFileName
    xstrId = afNamingByNaiyoId("R02_010", 0)
    xstrWorkFolderName = apRequestDataMap.GetStrNullToDefault(xstrId & "_WorkFolderName", "")
    xstrWorkFileName   = apRequestDataMap.GetStrNullToDefault(xstrId & "_WorkFileName", "")
    xstrFileId         = apRequestDataMap.GetStrNullToDefault(xstrId & "_FileId", "")
    xstrTargetFileName = ""

    'ファイルIDが無く、かつ仮フォルダ名・仮ファイル名が取れている場合はID採番
    If xstrWorkFolderName <> "" And _
       xstrWorkFileName   <> "" And _
       xstrFileId         = "" Then
        If (cfInsertUploadFile(apSpec.strId, xstrWorkFolderName, xstrWorkFileName, xstrFileId, xstrTargetFileName) <> G_CON_RESULT_CODE_SUCCESSFUL) Then
            Exit Function
        End If
        '採番後、入力のDictionaryに値設定
        If (apDicInputValues.Exists("R02_010")) Then
            apDicInputValues("R02_010") = xstrFileId
        End If
    End If

    '使用するファイルID保持
    apdicUseFileId.Add "R02_010", xstrFileId

    afComplement_MenuImage = True

End Function


Function afComplement_KouteiImage()
'************************************************************************
'*  関数名      : Function afComplement_KouteiImage
'*  機能概要    : 画像（調理工程）の補完処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    afComplement_KouteiImage = False

    '表示内容IDがある場合は、処理続行

    '工程の描画数取得
    Dim xlngKouteiCount
    xlngKouteiCount = apRequestDataMap.GetLng("hidKouteiIndex", 0)

    Dim xstrId
    Dim xstrWorkFolderName
    Dim xstrWorkFileName
    Dim xstrFileId
    Dim xstrTargetFileName
    Dim xstrEdaban
    Dim xstrHiddenValue

    Dim xIdx
    For xIdx = 0 To xlngKouteiCount - 1
        
        xstrEdaban         = apRequestDataMap.GetStrNullToDefault(afNamingByNaiyoId("R09_TXT", xIdx), "99999")
        xstrHiddenValue    = apRequestDataMap.GetStrNullToDefault(afNamingByNaiyoId("R09_HID", xIdx), "true")
        If xstrEdaban = "99999" Or xstrHiddenValue = "true" Then
            'CLONE元の隠し項目、または削除した工程のためスキップ
        Else
            'フォルダ名、ファイル名、ファイルID取得
            xstrId             = afNamingByNaiyoId("R09_010", xIdx)
            xstrWorkFolderName = apRequestDataMap.GetStrNullToDefault(xstrId & "_WorkFolderName", "")
            xstrWorkFileName   = apRequestDataMap.GetStrNullToDefault(xstrId & "_WorkFileName", "")
            xstrFileId         = apRequestDataMap.GetStrNullToDefault(xstrId & "_FileId", "")
            xstrTargetFileName = ""

            If xstrEdaban <> "" Then
                'ファイルIDが無く、かつ仮フォルダ名・仮ファイル名が取れている場合はID採番
                If xstrWorkFolderName <> "" And _
                    xstrWorkFileName  <> "" And _
                    xstrFileId        =  "" Then
                    If (cfInsertUploadFile(apSpec.strId, xstrWorkFolderName, xstrWorkFileName, xstrFileId, xstrTargetFileName) <> G_CON_RESULT_CODE_SUCCESSFUL) Then
                        Exit Function
                    End If
                End If

                'ファイルIDを設定
                If (apDicInputValues.Exists("R09_010_" & xstrEdaban)) Then
                    apDicInputValues("R09_010_" & xstrEdaban) = xstrFileId
                End If
            End If
        End If

        '使用するファイルID保持（KeyはHTMLのオブジェクト名と連動するため「xIdx」を使用）
        apdicUseFileId.Add "R09_010_" & xIdx, xstrFileId
    Next


    afComplement_KouteiImage = True

End Function

Sub asDeleteNoUseKoutei()
'************************************************************************
'*  関数名      : Sub asDeleteNoUseKoutei
'*  機能概要    : 入力無し工程の削除
'*  引数        : 無し
'*  備考        : 入力のない調理工程（画像、テキストともに空）を削除する
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrR0901Value
    Dim xstrR0902Value
    Dim xlngEdaban
    Dim xstrKey
    Dim xdicDeleteEdaban
    Dim xblnExistsOutput

    Set xdicDeleteEdaban = CreateObject("Scripting.Dictionary")

    xblnExistsOutput = False
    '削除対象を探す（R09_010、R09_020ともに空文字のデータを探す）
    For Each xstrKey in apDicInputValues.Keys()
        If (Mid(xstrKey, 1, 3) = "R09") Then
            xlngEdaban = Mid(xstrKey, InstrRev(xstrKey, "_") + 1)
            If apDicInputValues.Exists("R09_010_" & xlngEdaban) Then
                xstrR0901Value = apDicInputValues.Item("R09_010_" & xlngEdaban)
            Else
                xstrR0901Value = ""
            End If
            If apDicInputValues.Exists("R09_020_" & xlngEdaban) Then
                xstrR0902Value = apDicInputValues.Item("R09_020_" & xlngEdaban)
            Else
                xstrR0902Value = ""
            End If
            If (xstrR0901Value = "" And xstrR0902Value = "" And Not(xdicDeleteEdaban.Exists(xlngEdaban))) Then
                xdicDeleteEdaban.Add xlngEdaban, xlngEdaban
            End If
            If (xstrR0901Value <> "" Or xstrR0902Value <> "") Then
                '出力有りを保持
                xblnExistsOutput = True
            End If
        End If
    Next

    '出力が１件もない場合は、１つ残すため削除対象の先頭を削る
    If Not xblnExistsOutput Then
        For Each xstrKey in xdicDeleteEdaban.Keys()
            xdicDeleteEdaban.Remove(xstrKey)
            Exit For
        Next
    End If

    '入力値Dictionaryより削除
    For Each xstrKey in xdicDeleteEdaban
        If apDicInputValues.Exists("R09_010_" & xstrKey) Then
            apDicInputValues.Remove("R09_010_" & xstrKey)
        End If
        If apDicInputValues.Exists("R09_020_" & xstrKey) Then
            apDicInputValues.Remove("R09_020_" & xstrKey)
        End If
    Next
End Sub


Function afUpdateStandardKouteiFromWork()
'************************************************************************
'*  関数名      : Function afUpdateStandardKouteiFromWork
'*  機能概要    : C_調理工程表の作成（UPDATE）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 先に採番が走るので、UPDATEのみで動作OK
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateStandardKouteiFromWork = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""

    xSql = xSql & "UPDATE C_調理工程表 "
    xSql = xSql & " SET "
    xSql = xSql & "  C_調理工程表.調理工程区分      = WC_調理工程表.調理工程区分  "
    xSql = xSql & " ,C_調理工程表.作成日時 = CASE WHEN C_調理工程表.作成日時 = '' THEN ? ELSE C_調理工程表.作成日時 END "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                                 '作成日時, varchar(19)
    xSql = xSql & " ,C_調理工程表.公開ステータス    = ? " 
    Select Case aplngKoukaiStatus
        Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
            Call xParameterList.AddNumeric(P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT, 1, 0)     '公開ステータス, numeric(1, 0)
        Case P_CON_KOUKAISTATUS_STOP_NOWEDIT, P_CON_KOUKAISTATUS_STOP
            Call xParameterList.AddNumeric(P_CON_KOUKAISTATUS_STOP_NOWEDIT, 1, 0)       '公開ステータス, numeric(1, 0)
        Case Else
            Call xParameterList.AddNumeric(P_CON_KOUKAISTATUS_NON, 1, 0)                '公開ステータス, numeric(1, 0)
    End Select
    xSql = xSql & " ,C_調理工程表.企業CD            = WC_調理工程表.企業CD  "
    xSql = xSql & " ,C_調理工程表.業態CD            = WC_調理工程表.業態CD  "
    xSql = xSql & " ,C_調理工程表.店舗CD            = WC_調理工程表.店舗CD  "
    xSql = xSql & " ,C_調理工程表.ﾒﾆｭｰ区分          = WC_調理工程表.ﾒﾆｭｰ区分  "
    xSql = xSql & " ,C_調理工程表.ﾒﾆｭｰCD            = WC_調理工程表.ﾒﾆｭｰCD  "
    xSql = xSql & " ,C_調理工程表.新旧区分          = WC_調理工程表.新旧区分  "
    xSql = xSql & " ,C_調理工程表.ﾚｼﾋﾟ区分          = WC_調理工程表.ﾚｼﾋﾟ区分  "
    xSql = xSql & " ,C_調理工程表.ｻﾌﾞﾒﾆｭｰCD         = WC_調理工程表.ｻﾌﾞﾒﾆｭｰCD  "
    xSql = xSql & " ,C_調理工程表.選択レイアウトCD  = WC_調理工程表.選択レイアウトCD  "
    xSql = xSql & " ,C_調理工程表.ﾕｰｻﾞID            = ?  "
    xSql = xSql & " ,C_調理工程表.更新日付          = ?  "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)
    xSql = xSql & " FROM C_調理工程表  "
    xSql = xSql & "  INNER JOIN WC_調理工程表  "
    xSql = xSql & "  ON  C_調理工程表.調理工程表ID = WC_調理工程表.調理工程表ID  "
    xSql = xSql & "  AND WC_調理工程表.SESSIONID  = ?  "
    xSql = xSql & "  AND WC_調理工程表.作成日時   = ?  "
    xSql = xSql & "  AND WC_調理工程表.サーバー名 = ?  "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateStandardKouteiFromWork(makeKouteihyoAjax_save.asp)")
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
    
    afUpdateStandardKouteiFromWork = True

End Function


Function afDeleteStandardKouteiDetailFromWork()
'************************************************************************
'*  関数名      : Function afDeleteStandardKouteiDetailFromWork
'*  機能概要    : C_調理工程表詳細の削除（DELETE-INSERTのDELETE部分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteStandardKouteiDetailFromWork = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_調理工程表詳細] "
    xSql = xSql & "WHERE "
    xSql = xSql & "  調理工程表ID = ? "
    Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
    xSql = xSql & "  AND EXISTS ( "
    xSql = xSql & "  SELECT * "
    xSql = xSql & "  FROM [WC_調理工程表詳細] TBL_WORK "
    xSql = xSql & "  WHERE "
    xSql = xSql & "        TBL_WORK.SESSIONID  = ? "
    xSql = xSql & "    AND TBL_WORK.作成日時   = ? "
    xSql = xSql & "    AND TBL_WORK.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "    AND TBL_WORK.表示内容ID = [C_調理工程表詳細].表示内容ID "
    xSql = xSql & "  ) "

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteStandardKouteiDetailFromWork(makeKouteihyoAjax_save.asp)")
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
    
    afDeleteStandardKouteiDetailFromWork = True
    
End Function


Function afInsertStandardKouteiDetailFromWork()
'************************************************************************
'*  関数名      : Function afInsertStandardKouteiDetailFromWork
'*  機能概要    : C_調理工程表詳細の作成（DELETE-INSERTのINSERT部分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertStandardKouteiDetailFromWork = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [C_調理工程表詳細] "
    xSql = xSql & "( "
    xSql = xSql & "    調理工程表ID "
    xSql = xSql & "  , 表示内容ID "
    xSql = xSql & "  , 帳票項目ID "
    xSql = xSql & "  , 枝番 "
    xSql = xSql & "  , 入力値 "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "    調理工程表ID "
    xSql = xSql & "  , 表示内容ID "
    xSql = xSql & "  , 帳票項目ID "
    xSql = xSql & "  , 枝番 "
    xSql = xSql & "  , 入力値 "
    xSql = xSql & "  , ? AS ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "  , ? AS 更新日付 "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)
    xSql = xSql & "FROM [WC_調理工程表詳細] "
    xSql = xSql & "WHERE "
    xSql = xSql & "      SESSIONID  = ? "
    xSql = xSql & "  AND 作成日時   = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertStandardKouteiDetailFromWork(makeKouteihyoAjax_save.asp)")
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
    
    afInsertStandardKouteiDetailFromWork = True
    
End Function


Function afUpdateStandardKouteiDetailOldData()
'************************************************************************
'*  関数名      : Function afUpdateStandardKouteiDetailOldData
'*  機能概要    : C_一時保存_調理工程表詳細の更新（使わなくなった表示内容ID＋枝番に対する更新）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateStandardKouteiDetailOldData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [C_調理工程表詳細] "
    xSql = xSql & "SET "
    xSql = xSql & "    帳票項目ID = '' "
    xSql = xSql & "  , ﾕｰｻﾞID = ? "
    xSql = xSql & "  , 更新日付 = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)
    xSql = xSql & "WHERE "
    xSql = xSql & "  調理工程表ID = ? "
    Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
    xSql = xSql & "  AND NOT EXISTS ( "
    xSql = xSql & "  SELECT * "
    xSql = xSql & "  FROM [WC_調理工程表詳細] TBL_WORK "
    xSql = xSql & "  WHERE "
    xSql = xSql & "        TBL_WORK.SESSIONID  = ? "
    xSql = xSql & "    AND TBL_WORK.作成日時   = ? "
    xSql = xSql & "    AND TBL_WORK.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "    AND TBL_WORK.表示内容ID = [C_調理工程表詳細].表示内容ID "
    xSql = xSql & "  ) "

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateStandardKouteiDetailOldData(makeKouteihyoAjax_save.asp)")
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
    
    afUpdateStandardKouteiDetailOldData = True
    
End Function


Function afInsertTemporaryKouteiFromWork()
'************************************************************************
'*  関数名      : Function afInsertTemporaryKouteiFromWork
'*  機能概要    : C_一時保存_調理工程表の作成（DELETE-INSERTのINSERT部分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTemporaryKouteiFromWork = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [C_一時保存_調理工程表] "
    xSql = xSql & "( "
    xSql = xSql & "    調理工程表ID "
    xSql = xSql & "  , 調理工程区分 "
    xSql = xSql & "  , 選択レイアウトCD "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "    調理工程表ID "
    xSql = xSql & "  , 調理工程区分 "
    xSql = xSql & "  , 選択レイアウトCD "
    xSql = xSql & "  , ? AS ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "  , ? AS 更新日付 "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)
    xSql = xSql & "FROM [WC_調理工程表] "
    xSql = xSql & "WHERE "
    xSql = xSql & "      SESSIONID  = ? "
    xSql = xSql & "  AND 作成日時   = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTemporaryKouteiFromWork(makeKouteihyoAjax_save.asp)")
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
    
    afInsertTemporaryKouteiFromWork = True
    
End Function


Function afDeleteTemporaryKouteiDetailFromWork()
'************************************************************************
'*  関数名      : Function afDeleteTemporaryKouteiDetailFromWork
'*  機能概要    : C_一時保存_調理工程表詳細の削除（DELETE-INSERTのDELETE部分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTemporaryKouteiDetailFromWork = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_一時保存_調理工程表詳細] "
    xSql = xSql & "WHERE "
    xSql = xSql & "  調理工程表ID = ? "
    Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
    xSql = xSql & "  AND EXISTS ( "
    xSql = xSql & "  SELECT * "
    xSql = xSql & "  FROM [WC_調理工程表詳細] TBL_WORK "
    xSql = xSql & "  WHERE "
    xSql = xSql & "        TBL_WORK.SESSIONID  = ? "
    xSql = xSql & "    AND TBL_WORK.作成日時   = ? "
    xSql = xSql & "    AND TBL_WORK.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "    AND TBL_WORK.表示内容ID = [C_一時保存_調理工程表詳細].表示内容ID "
    xSql = xSql & "  ) "

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTemporaryKouteiDetailFromWork(makeKouteihyoAjax_save.asp)")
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
    
    afDeleteTemporaryKouteiDetailFromWork = True
    
End Function


Function afInsertTemporaryKouteiDetailFromWork()
'************************************************************************
'*  関数名      : Function afInsertTemporaryKouteiDetailFromWork
'*  機能概要    : C_一時保存_調理工程表詳細の作成（DELETE-INSERTのINSERT部分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertTemporaryKouteiDetailFromWork = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [C_一時保存_調理工程表詳細] "
    xSql = xSql & "( "
    xSql = xSql & "    調理工程表ID "
    xSql = xSql & "  , 表示内容ID "
    xSql = xSql & "  , 帳票項目ID "
    xSql = xSql & "  , 枝番 "
    xSql = xSql & "  , 入力値 "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "    調理工程表ID "
    xSql = xSql & "  , 表示内容ID "
    xSql = xSql & "  , 帳票項目ID "
    xSql = xSql & "  , 枝番 "
    xSql = xSql & "  , 入力値 "
    xSql = xSql & "  , ? AS ﾕｰｻﾞID "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    xSql = xSql & "  , ? AS 更新日付 "
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)
    xSql = xSql & "FROM [WC_調理工程表詳細] "
    xSql = xSql & "WHERE "
    xSql = xSql & "      SESSIONID  = ? "
    xSql = xSql & "  AND 作成日時   = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertTemporaryKouteiDetailFromWork(makeKouteihyoAjax_save.asp)")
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
    
    afInsertTemporaryKouteiDetailFromWork = True
    
End Function


Function afUpdateTemporaryKouteiDetailOldData()
'************************************************************************
'*  関数名      : Function afUpdateTemporaryKouteiDetailOldData
'*  機能概要    : C_一時保存_調理工程表詳細の更新（使わなくなった表示内容ID＋枝番に対する更新）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateTemporaryKouteiDetailOldData = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE [C_一時保存_調理工程表詳細] "
    xSql = xSql & "SET "
    xSql = xSql & "    帳票項目ID = '' "
    xSql = xSql & "  , ﾕｰｻﾞID = ? "
    xSql = xSql & "  , 更新日付 = ? "
    Call xParameterList.AddVarchar(apstrLogonUserId, 8)                     'ﾕｰｻﾞID, varchar(8)
    Call xParameterList.AddVarchar(apstrUpdateDate, 19)                     '更新日付, varchar(19)
    xSql = xSql & "WHERE "
    xSql = xSql & "  調理工程表ID = ? "
    Call xParameterList.AddVarchar(apstrBaseKouteihyoId, 32)                '調理工程表ID, varchar(32)
    xSql = xSql & "  AND NOT EXISTS ( "
    xSql = xSql & "  SELECT * "
    xSql = xSql & "  FROM [WC_調理工程表詳細] TBL_WORK "
    xSql = xSql & "  WHERE "
    xSql = xSql & "        TBL_WORK.SESSIONID  = ? "
    xSql = xSql & "    AND TBL_WORK.作成日時   = ? "
    xSql = xSql & "    AND TBL_WORK.サーバー名 = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)                     'サーバー名, varchar(20)
    xSql = xSql & "    AND TBL_WORK.表示内容ID = [C_一時保存_調理工程表詳細].表示内容ID "
    xSql = xSql & "  ) "

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateTemporaryKouteiDetailOldData(makeKouteihyoAjax_save.asp)")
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
    
    afUpdateTemporaryKouteiDetailOldData = True
    
End Function


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xMessage
    Dim xstrKey
    Select Case aplngResultCode
    Case P_CON_RESULT_CODE_SAVE_STANDARD_OK, P_CON_RESULT_CODE_SAVE_TEMPORARY_OK, P_CON_RESULT_CODE_SAVE_PREVIEW_OK
        '"登録が終了しました。"
        xMessage = afGetMessage(aplngResultCode)
    Case P_CON_RESULT_CODE_SAVE_IMAGE_ERROR
        '画像登録エラー
        xMessage = afGetMessage(aplngResultCode)
    Case P_CON_RESULT_CODE_SAVE_DELETED
        '他ユーザー削除済み
        xMessage = afGetMessage(aplngResultCode)
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
,"strWorkCreateDate": "<% cwStr(apstrWorkCreateDate) %>"
,"strKouteihyoId"   : "<% cwStr(apstrBaseKouteihyoId) %>"
<% 
    For Each xstrKey In apdicUseFileId.Keys
    %>
        ,"<% cwStr(xstrKey) %>" : "<% cwStr(apdicUseFileId.Item(xstrKey)) %>"
    <%
    Next    
 %>
}
<%
End Sub
%>

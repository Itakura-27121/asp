<!-- default_vbsfunction.asp -->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_vbsfunction.asp
'*  機能概要    : プログラム固有の画面共通関数VBScript
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************

Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case P_CON_RESULT_CODE_SAVE_STANDARD_OK
        xMessage = "調理工程表の作成が完了しました。<br/>続いて、調理工程表の「公開設定」を実施してください。"
    Case P_CON_RESULT_CODE_SAVE_TEMPORARY_OK
        xMessage = "調理工程表情報を一時保存しました。<br/>作成作業を再開する場合は、調理工程表一覧もしくは下の『作成作業再開』ボタンを押下してください。"
    Case P_CON_RESULT_CODE_SAVE_PREVIEW_OK
        xMessage = ""
    Case P_CON_RESULT_CODE_SAVE_IMAGE_ERROR
        xMessage = "画像の登録でエラーが発生しました。"
    Case P_CON_RESULT_CODE_DELETE_OK
        xMessage = "調理工程表の削除が完了しました。"
    Case P_CON_RESULT_CODE_KOUKAI_OK
        xMessage = "公開処理が完了しました。"
    Case P_CON_RESULT_CODE_KIGYO_MASTER_NONE
        '"企業マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "企業")
    Case P_CON_RESULT_CODE_TENPO_MASTER_NONE
        '"店舗マスタが登録されていません。"
        xMessage = Replace(MSG_INF005, "{0}", "店舗")
    Case P_CON_RESULT_CODE_KOUTEIHYO_ERROR, P_CON_RESULT_CODE_SAVE_DELETED
        xMessage = "他ユーザによりデータが削除されています。<br/>調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_TEMPORARY_DELETED
        xMessage = "他ユーザにより一時保存データが削除、または作成完了処理が行われています。<br/>調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_KOUKAI_DELETED
        xMessage = "他ユーザにより対象の調理工程表が削除されています。<br/>調理工程表一覧画面から検索しなおしてください。"
    Case P_CON_RESULT_CODE_KOUTEIHYO_TEMP_ERROR
        xMessage = "調理工程の一時保存情報が取得できません。"
    Case P_CON_RESULT_CODE_LAYOUT_ERROR
        xMessage = "指定したレイアウトの情報が取得できません。"
    Case P_CON_RESULT_CODE_MENU_ERROR
        xMessage = "メニューの情報が取得できません。"
    Case P_CON_RESULT_CODE_RECIPE_EXPAND_SET_ERROR
        xMessage = "レシピ情報の作成準備に失敗しました。"
    Case P_CON_RESULT_CODE_RECIPE_EXPAND_RUN_ERROR
        xMessage = "レシピ情報の作成に失敗しました。"
    Case P_CON_RESULT_CODE_RECIPE_EXPAND_GET_ERROR
        xMessage = "レシピ情報の取得に失敗しました。"
    Case P_CON_RESULT_CODE_ALLERGEN_GET_ERROR
        xMessage = "アレルゲン情報が取得できません。"
    Case P_CON_RESULT_CODE_CALLORY_GET_ERROR
        xMessage = "カロリー情報が取得できません。"
    Case P_CON_RESULT_CODE_SAFTYFOOD_INFO_GET_ERROR
        xMessage = "食の安心情報が取得できません。"
    Case P_CON_RESULT_CODE_LAYOUT_NONE
        xMessage = "レイアウトの指定がありません。"
    Case P_CON_RESULT_CODE_KOUTEIHYO_SNAP_ERROR
        xMessage = "調理工程の最新公開情報が取得できません。"
    Case P_CON_RESULT_CODE_KOUTEIHYO_NONE
        xMessage = "調理工程表の指定がありません。"
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function

Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
%>
<div id="idCommonMessageBlock" class="nodisp messageBlock center" style="margin-top:20px; margin-bottom:20px;">
    <% 'メッセージ表示部分' %>
    <div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>

    <% '一時保存終了時の、ボタン表示部分' %>
    <div class="nodisp" id="divFinishTemporary" style="width:900px; text-align:center;">
        <img src="<% cwStr(G_CON_IMG_BTN_RESTART_CREATION) %>" name="imgRestart" class="img_button center" style="margin: 10px 10px 10px 0px;" alt="作成作業再開" title="作成作業再開" />
    </div>
    <% '業態メニュー・半製品終了時の、ボタン表示部分' %>
    <div class="nodisp" id="divFinishGyotaiHanseihin" style="width:900px; text-align:center;">
        <table style="width:100%;margin-top:10px">
            <tr>
                <td class="cell_left" style="width:60%; vertical-align:middle;">
                    <div class="forMessage" style="margin-left:250px">
                        全ての対象店舗へ公開する場合はこちら　⇒
                    </div>
                </td>
                <td class="cell_left" style="vertical-align:middle">
                    <img src="<% cwStr(G_CON_IMG_BTN_START_KOUKAI_ROUNDED_RECT) %>" name="imgKoukaiAll" class="img_button center" style="margin: 5px 10px 5px 0px;" alt="公開開始" title="公開開始" />
                </td>
            </tr>
            <tr>
                <td class="cell_left" style="width:60%; vertical-align:middle;">
                    <div class="forMessage" style="margin-left:250px">
                        非公開にする店舗を選択する場合はこちら　⇒
                    </div>
                </td>
                <td class="cell_left" style="vertical-align:middle">
                    <img src="<% cwStr(G_CON_IMG_BTN_SETTING_KOUKAISAKI_ROUNDED_RECT) %>" name="imgSelectHikoukai" class="img_button center" style="margin: 5px 10px 5px 0px;" alt="公開先設定" title="公開先設定" />
                </td>
            </tr>
        </table>
    </div>
    <% '店舗メニュー終了時の、ボタン表示部分' %>
    <div class="nodisp center" id="divFinishTenpo" style="width:900px; text-align:center;">
        <table style="width:100%;margin-top:10px">
            <tr>
                <td class="cell_left" style="width:55%; vertical-align:middle">
                    <div class="forMessage" style="margin-left:280px">
                        店舗へ公開する場合はこちら　⇒
                    </div>
                </td>
                <td class="cell_left" style="vertical-align:middle">
                    <img src="<% cwStr(G_CON_IMG_BTN_START_KOUKAI_ROUNDED_RECT) %>" name="imgKoukaiTenpo" class="img_button center" style="margin: 5px 10px 5px 0px;" alt="公開開始" title="公開開始" />
                </td>
            </tr>
        </table>
    </div>
    <% '削除時の、ボタン表示部分' %>
    <div class="nodisp" id="divFinishDelete" style="width:900px; text-align:center;">
        <table style="width:100%;margin-top:10px">
            <tr>
                <td class="cell_left" style="width:60%; vertical-align:middle">
                    <div class="forMessage center" style="margin-left:240px">
                        業態メニューで作成された調理工程が存在します。<br />
                        店舗でこの業態調理工程表を使用しますか？
                    </div>
                </td>
                <td>
                    <img src="<% cwStr(G_CON_IMG_BTN_START_KOUKAI_ROUNDED_RECT) %>" name="imgKoukaiGyotai" class="img_button center" style="margin: 5px 10px 5px 0px;" alt="公開開始" title="公開開始" />
                </td>
            </tr>
        </table>
    </div>
    <% '公開完了実施時' %>
    <div class="nodisp" id="divFinishKoukai" style="width:900px; text-align:center;">
        <table style="width:100%;margin-top:10px">
            <tr>
                <td>
                    <div class="forMessage center" id="divWatchingExe">
                        <marquee scrollamount="10">
	                        <span class="forMessage">～ 公開データの作成中です。処理が完了するまでしばらくお待ちください。～</span>
                        </marquee>

                    </div>
                </td>
            </tr>
        </table>
    </div>
</div>
<%
End Sub


Function afGetStandard_ChouriKouteihyoById(ByVal vlngKouteihyoId)
'************************************************************************
'*  関数名      : Function afGetStandard_ChouriKouteihyoById
'*  機能概要    : C_調理工程表　の取得
'*  引数        : ByVal vlngKouteihyoId   : 調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetStandard_ChouriKouteihyoById = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "   [調理工程表ID] "
    xSql = xSql & "  ,[調理工程区分] "
    xSql = xSql & "  ,[作成日時] "
    xSql = xSql & "  ,[公開ステータス] "
    xSql = xSql & "  ,[公開日時] "
    xSql = xSql & "  ,[企業CD] "
    xSql = xSql & "  ,[業態CD] "
    xSql = xSql & "  ,[店舗CD] "
    xSql = xSql & "  ,[ﾒﾆｭｰ区分] "
    xSql = xSql & "  ,[ﾒﾆｭｰCD] "
    xSql = xSql & "  ,[新旧区分] "
    xSql = xSql & "  ,[ﾚｼﾋﾟ区分] "
    xSql = xSql & "  ,[ｻﾌﾞﾒﾆｭｰCD] "
    xSql = xSql & "  ,[選択レイアウトCD] "
    xSql = xSql & "  ,[ﾕｰｻﾞID] "
    xSql = xSql & "  ,[更新日付] "
    xSql = xSql & "FROM [C_調理工程表] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [調理工程表ID] = ? "

    Call xParameterList.AddNumeric(vlngKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)

    Set apDBResult_Standard_ChouriKouteihyo = cfSelectArrayData(xSql, xParameterList, "afGetStandard_ChouriKouteihyoById(default_vbsfunction.asp)")
    Select Case apDBResult_Standard_ChouriKouteihyo.Code
    Case SQL_SUCCESS
        afGetStandard_ChouriKouteihyoById = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetStandard_ChouriKouteihyoById(default_vbsfunction.asp)", "C_調理工程表【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If apDBResult_Standard_ChouriKouteihyo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afGetStandard_ChouriKouteiDetailById(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afGetStandard_ChouriKouteiDetailById
'*  機能概要    : C_調理工程表詳細　の取得
'*  引数        : ByVal vstrKouteihyoId   : 調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Const X_CON_IDX_STD_KOUTEI_DETAIL_KOUTEIHYOID      = 0   '調理工程表ID
    Const X_CON_IDX_STD_KOUTEI_DETAIL_HYOJI_NAIYOUID   = 1   '表示内容ID
    Const X_CON_IDX_STD_KOUTEI_DETAIL_CHOHYO_KOUMOKUID = 2   '帳票項目ID
    Const X_CON_IDX_STD_KOUTEI_DETAIL_EDABAN           = 3   '枝番
    Const X_CON_IDX_STD_KOUTEI_DETAIL_VALUE            = 4   '入力値

    Dim xIdx
    Dim xstrKey
    Dim xstrNaiyoId
    Dim xstrValue
    Dim xstrEdaban

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetStandard_ChouriKouteiDetailById = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "   [調理工程表ID] "
    xSql = xSql & "  ,[表示内容ID] "
    xSql = xSql & "  ,[帳票項目ID] "
    xSql = xSql & "  ,[枝番] "
    xSql = xSql & "  ,[入力値] "
    xSql = xSql & "FROM [C_調理工程表詳細] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [調理工程表ID] = ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "   [帳票項目ID] "
    xSql = xSql & "  ,[枝番] "

    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetStandard_ChouriKouteiDetailById(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetStandard_ChouriKouteiDetailById = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetStandard_ChouriKouteiDetailById(default_vbsfunction.asp)", "C_調理工程表詳細【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

    '取得結果のDictionary化
    Set apDicInitialValuesStandard = CreateObject("Scripting.Dictionary")
    
    For xIdx = 0 to xDBResult.RecordCnt - 1
        xstrNaiyoId = xDBResult.RecordTbl(X_CON_IDX_STD_KOUTEI_DETAIL_HYOJI_NAIYOUID, xIdx)
        xstrEdaban  = xDBResult.RecordTbl(X_CON_IDX_STD_KOUTEI_DETAIL_EDABAN, xIdx)
        xstrKey     = xstrNaiyoId & "_" & xstrEdaban
        xstrValue   = xDBResult.RecordTbl(X_CON_IDX_STD_KOUTEI_DETAIL_VALUE, xIdx)
        apDicInitialValuesStandard.Add xstrKey, xstrValue 
    Next 

End Function


Function afGetTemporary_ChouriKouteihyoById(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afGetTemporary_ChouriKouteihyoById
'*  機能概要    : C_一時保存_調理工程表　の取得
'*  引数        : ByVal vstrKouteihyoId   : 調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetTemporary_ChouriKouteihyoById = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "   [調理工程表ID] "
    xSql = xSql & "  ,[調理工程区分] "
    xSql = xSql & "  ,[選択レイアウトCD] "
    xSql = xSql & "  ,[ﾕｰｻﾞID] "
    xSql = xSql & "  ,[更新日付] "
    xSql = xSql & "FROM [C_一時保存_調理工程表] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [調理工程表ID] = ? "

    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)

    Set apDBResult_Temporary_ChouriKouteihyo = cfSelectArrayData(xSql, xParameterList, "afGetTemporary_ChouriKouteihyoById(default_vbsfunction.asp)")
    Select Case apDBResult_Temporary_ChouriKouteihyo.Code
    Case SQL_SUCCESS
        afGetTemporary_ChouriKouteihyoById = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetTemporary_ChouriKouteihyoById(default_vbsfunction.asp)", "C_一時保存_調理工程表【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If apDBResult_Temporary_ChouriKouteihyo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afGetTemporary_ChouriKouteiDetailById(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afGetTemporary_ChouriKouteiDetailById
'*  機能概要    : C_一時保存_調理工程表詳細　の取得
'*  引数        : ByVal vlngKouteihyoId   : 調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Const X_CON_IDX_TMP_KOUTEI_DETAIL_KOUTEIHYOID      = 0   '調理工程表ID
    Const X_CON_IDX_TMP_KOUTEI_DETAIL_HYOJI_NAIYOUID   = 1   '表示内容ID
    Const X_CON_IDX_TMP_KOUTEI_DETAIL_CHOHYO_KOUMOKUID = 2   '帳票項目ID
    Const X_CON_IDX_TMP_KOUTEI_DETAIL_EDABAN           = 3   '枝番
    Const X_CON_IDX_TMP_KOUTEI_DETAIL_VALUE            = 4   '入力値

    Dim xIdx
    Dim xstrKey
    Dim xstrNaiyoId
    Dim xstrValue
    Dim xstrEdaban

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTemporary_ChouriKouteiDetailById = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "   [調理工程表ID] "
    xSql = xSql & "  ,[表示内容ID] "
    xSql = xSql & "  ,[帳票項目ID] "
    xSql = xSql & "  ,[枝番] "
    xSql = xSql & "  ,[入力値] "
    xSql = xSql & "  ,[ﾕｰｻﾞID] "
    xSql = xSql & "  ,[更新日付] "
    xSql = xSql & "FROM [C_一時保存_調理工程表詳細] WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [調理工程表ID] = ? "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "   [帳票項目ID] "
    xSql = xSql & "  ,[枝番] "

    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTemporary_ChouriKouteiDetailById(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetTemporary_ChouriKouteiDetailById = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetTemporary_ChouriKouteiDetailById(default_vbsfunction.asp)", "C_一時保存_調理工程表詳細【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

    '取得結果のDictionary化
    Set apDicInitialValuesTemporary = CreateObject("Scripting.Dictionary")

    For xIdx = 0 to xDBResult.RecordCnt - 1
        xstrNaiyoId = xDBResult.RecordTbl(X_CON_IDX_TMP_KOUTEI_DETAIL_HYOJI_NAIYOUID, xIdx)
        xstrEdaban  = xDBResult.RecordTbl(X_CON_IDX_TMP_KOUTEI_DETAIL_EDABAN, xIdx)
        xstrKey     = xstrNaiyoId & "_" & xstrEdaban
        xstrValue   = xDBResult.RecordTbl(X_CON_IDX_TMP_KOUTEI_DETAIL_VALUE, xIdx)
        apDicInitialValuesTemporary.Add xstrKey, xstrValue 
    Next 

End Function


Function afMakeInitialValuesDictionaryTableMain()
'************************************************************************
'*  関数名      : afMakeInitialValuesDictionaryTableMain()
'*  機能概要    : 調理工程表の初期データ作成メイン
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xstrKey
    Set afMakeInitialValuesDictionaryTableMain = CreateObject("Scripting.Dictionary")
    If apstrBaseKouteihyoId = "0" And apstrCopyKouteihyoId = "0" Then
        '工程表ID指定なし、複写でもない場合は初期値無し
    Else
        Select Case aplngCreateStatus
            Case P_CON_CREATESTATUS_TEMPORARY, P_CON_CREATESTATUS_CREATEDANDTMP
                '一時保存有り時は、一時保存から作成
                For Each xstrKey In apDicInitialValuesTemporary.Keys()
                    afMakeInitialValuesDictionaryTableMain.Add xstrKey, apDicInitialValuesTemporary.Item(xstrKey)
                Next
            Case Else
                '一時保存無し時は、基本のから作成
                For Each xstrKey In apDicInitialValuesStandard.Keys()
                    afMakeInitialValuesDictionaryTableMain.Add xstrKey, apDicInitialValuesStandard.Item(xstrKey)
                Next
        End Select
    End If
End Function

Function afGetHistoryLatest_ChouriKouteihyoById(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afGetHistoryLatest_ChouriKouteihyoById
'*  機能概要    : C_履歴_調理工程表　の最新公開情報取得
'*  引数        : ByVal vstrKouteihyoId   : 調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetHistoryLatest_ChouriKouteihyoById = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "   [調理工程表履歴ID] "
    xSql = xSql & "  ,[調理工程表ID] "
    xSql = xSql & "  ,[調理工程区分] "
    xSql = xSql & "  ,[個別店舗用店舗CD] "
    xSql = xSql & "  ,[公開日時] "
    xSql = xSql & "  ,[企業CD] "
    xSql = xSql & "  ,[業態CD] "
    xSql = xSql & "  ,[店舗CD] "
    xSql = xSql & "  ,[ﾒﾆｭｰ区分] "
    xSql = xSql & "  ,[ﾒﾆｭｰCD] "
    xSql = xSql & "  ,[新旧区分] "
    xSql = xSql & "  ,[ﾚｼﾋﾟ区分] "
    xSql = xSql & "  ,[ﾕｰｻﾞID] "
    xSql = xSql & "  ,[更新日付] "
    xSql = xSql & " FROM [C_履歴_調理工程表] WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "  [調理工程表ID] = ? "
    xSql = xSql & "  AND [個別店舗用店舗CD] = 0 "              '作成画面は店舗個別用店舗CDが設定されてるレコードは使わない
    xSql = xSql & " ORDER BY "
    xSql = xSql & "  [公開日時] DESC "

    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)   '調理工程表ID:Numeric(32, 0)

    Set apDBResult_History_ChouriKouteihyo = cfSelectArrayData(xSql, xParameterList, "afGetHistoryLatest_ChouriKouteihyoById(default_vbsfunction.asp)")
    Select Case apDBResult_History_ChouriKouteihyo.Code
    Case SQL_SUCCESS
        afGetHistoryLatest_ChouriKouteihyoById = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetHistoryLatest_ChouriKouteihyoById(default_vbsfunction.asp)", "C_履歴_調理工程表【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If apDBResult_History_ChouriKouteihyo.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function

Function afGetHistoryLatest_ChouriKouteiDetailById(ByVal vstrKouteihyoRirekiId)
'************************************************************************
'*  関数名      : Function afGetHistoryLatest_ChouriKouteiDetailById
'*  機能概要    : C_履歴_調理工程表詳細　の最新データの取得（Dictionaryまで作成）
'*  引数        : ByVal vstrKouteihyoRirekiId   : 調理工程表履歴ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    '**C_一時保存_調理工程表詳細は個別に定義**
    Const X_CON_IDX_SNAP_KOUTEI_DETAIL_KOUTEIHYOID      = 0   '調理工程表ID
    Const X_CON_IDX_SNAP_KOUTEI_DETAIL_HYOJI_NAIYOUID   = 1   '表示内容ID
    Const X_CON_IDX_SNAP_KOUTEI_DETAIL_CHOHYO_KOUMOKUID = 2   '帳票項目ID
    Const X_CON_IDX_SNAP_KOUTEI_DETAIL_EDABAN           = 3   '枝番
    Const X_CON_IDX_SNAP_KOUTEI_DETAIL_VALUE            = 4   '入力値

    Dim xSql
    Dim xParameterList
    
    Dim xIdx
    Dim xstrKey
    Dim xstrNaiyoId
    Dim xstrValue
    Dim xstrEdaban

    afGetHistoryLatest_ChouriKouteiDetailById = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "   [調理工程表ID] "
    xSql = xSql & "  ,[表示内容ID] "
    xSql = xSql & "  ,[帳票項目ID] "
    xSql = xSql & "  ,[枝番] "
    xSql = xSql & "  ,[入力値] "
    xSql = xSql & "  ,[ﾕｰｻﾞID] "
    xSql = xSql & "  ,[更新日付] "
    xSql = xSql & " FROM [C_履歴_調理工程表詳細] WITH(NOLOCK) "
    xSql = xSql & " WHERE "
    xSql = xSql & "   [調理工程表履歴ID] = ? "
    xSql = xSql & " ORDER BY "
    xSql = xSql & "   [帳票項目ID] "
    xSql = xSql & "  ,[枝番] "

    Call xParameterList.AddNumeric(vstrKouteihyoRirekiId, 32, 0)   '調理工程表履歴ID:Numeric(32, 0)
    
    Set apDBResult_History_ChouriKouteihyoDetail = cfSelectArrayData(xSql, xParameterList, "afGetHistoryLatest_ChouriKouteiDetailById(default_vbsfunction.asp)")
    Select Case apDBResult_History_ChouriKouteihyoDetail.Code
    Case SQL_SUCCESS
        afGetHistoryLatest_ChouriKouteiDetailById = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetHistoryLatest_ChouriKouteiDetailById(default_vbsfunction.asp)", "C_調理工程表【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If apDBResult_History_ChouriKouteihyoDetail.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

    '詳細情報のDictionary化
    'Dictionaryオブジェクト作成
    Set apDicLatestKoukaiValues = CreateObject("Scripting.Dictionary")

    For xIdx = 0 to apDBResult_History_ChouriKouteihyoDetail.RecordCnt - 1
        xstrNaiyoId = apDBResult_History_ChouriKouteihyoDetail.RecordTbl(X_CON_IDX_SNAP_KOUTEI_DETAIL_HYOJI_NAIYOUID, xIdx)
        xstrEdaban  = apDBResult_History_ChouriKouteihyoDetail.RecordTbl(X_CON_IDX_SNAP_KOUTEI_DETAIL_EDABAN, xIdx)
        xstrKey     = xstrNaiyoId & "_" & xstrEdaban
        xstrValue   = apDBResult_History_ChouriKouteihyoDetail.RecordTbl(X_CON_IDX_SNAP_KOUTEI_DETAIL_VALUE, xIdx)
        apDicLatestKoukaiValues.Add xstrKey, xstrValue 
    Next 

End Function


Function afGetLayoutDetailJoin(ByVal vlngLayoutCode)
'************************************************************************
'*  関数名      : Function afGetLayoutDetailJoin
'*  機能概要    : M_調理工程帳票レイアウト詳細(帳票項目、表示内容もJOIN)　の取得
'*  引数        : ByVal vlngLayoutCode   : 帳票レイアウトCD
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    afGetLayoutDetailJoin = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT  "
    'レイアウト詳細の項目
    xSql = xSql & "   [M_調理工程帳票レイアウト詳細].[レイアウトCD] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[帳票項目ID] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[項目No] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[項目非表示化] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[表示内容ID] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[帳票項目名] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[表示位置] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[端数処理区分] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[端数処理有効桁数] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[出力書式] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[店舗非表示化] "
    xSql = xSql & "  ,[M_調理工程帳票レイアウト詳細].[未入力時非表示化] "
    '帳票項目IDの項目
    xSql = xSql & "  ,[MNT_調理工程表_帳票項目ID].[繰返し有無] "
    xSql = xSql & "  ,[MNT_調理工程表_帳票項目ID].[列バイト数] "
    xSql = xSql & "  ,[MNT_調理工程表_帳票項目ID].[行数] "
    '表示内容IDの項目
    xSql = xSql & "  ,[MNT_調理工程表_表示内容ID].[区分] "
    xSql = xSql & "  ,[MNT_調理工程表_表示内容ID].[入力元] "
    xSql = xSql & "  ,[MNT_調理工程表_表示内容ID].[標準帳票項目名] "
    xSql = xSql & "  ,[MNT_調理工程表_表示内容ID].[書式種別] "
    xSql = xSql & "  ,[MNT_調理工程表_表示内容ID].[入力時注意事項] "
    xSql = xSql & "FROM [M_調理工程帳票レイアウト詳細] WITH(NOLOCK) "
    xSql = xSql & "INNER JOIN [MNT_調理工程表_帳票項目ID] WITH(NOLOCK) "
    xSql = xSql & "  ON  MNT_調理工程表_帳票項目ID.帳票項目ID = M_調理工程帳票レイアウト詳細.帳票項目ID "
    xSql = xSql & "INNER JOIN [MNT_調理工程表_表示内容ID] WITH(NOLOCK) "
    xSql = xSql & "  ON  MNT_調理工程表_表示内容ID.表示内容ID = M_調理工程帳票レイアウト詳細.表示内容ID "
    xSql = xSql & "WHERE "
    xSql = xSql & "  [M_調理工程帳票レイアウト詳細].[レイアウトCD] = ? "
    Call xParameterList.AddNumeric(vlngLayoutCode, 4, 0)   'レイアウトCD:Numeric(4, 0)
    xSql = xSql & "  AND [M_調理工程帳票レイアウト詳細].[項目非表示化] = 0 "
    
    Set apDBResult_LayoutDetailJoin = cfSelectArrayData(xSql, xParameterList, "afGetLayoutDetailJoin(default_vbsfunction.asp)")
    Select Case apDBResult_LayoutDetailJoin.Code
    Case SQL_SUCCESS
        afGetLayoutDetailJoin = True
    Case SQL_DATA_NONE
        'NOTFOUND時はFalseで終了
        Call csOutputLogDebug("afGetLayoutDetailJoin(default_vbsfunction.asp)", "M_調理工程帳票レイアウト詳細【NOTFOUND】", agblnDebugMode)
    Case Else
        'SQL_NG
        If apDBResult_LayoutDetailJoin.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing
End Function

Function afDeleteKouteiNotKoukaiTenpo(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afDeleteKouteiNotKoukaiTenpo
'*  機能概要    : C_調理工程表非公開店舗の削除
'*  引数        : ByVal vstrKouteihyoId：調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteKouteiNotKoukaiTenpo = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_調理工程表非公開店舗] "
    xSql = xSql & "WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteKouteiNotKoukaiTenpo(default_vbsfunction.asp)")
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
    
    afDeleteKouteiNotKoukaiTenpo = True
    
End Function


Function afDeleteTemporaryKoutei(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afDeleteTemporaryKoutei
'*  機能概要    : C_一時保存_調理工程表の削除（DELETE-INSERTのDELETE部分）
'*  引数        : ByVal vstrKouteihyoId：調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTemporaryKoutei = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_一時保存_調理工程表] "
    xSql = xSql & "WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTemporaryKoutei(default_vbsfunction.asp)")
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
    
    afDeleteTemporaryKoutei = True
    
End Function

Function afDeleteTemporaryDetail(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afDeleteTemporaryDetail
'*  機能概要    : C_一時保存_調理工程表詳細の削除
'*  引数        : ByVal vstrKouteihyoId：調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteTemporaryDetail = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_一時保存_調理工程表詳細] "
    xSql = xSql & "WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteTemporaryDetail(default_vbsfunction.asp)")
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
    
    afDeleteTemporaryDetail = True
    
End Function

Function afDeleteStandardKoutei(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afDeleteStandardKoutei
'*  機能概要    : C_調理工程表の削除
'*  引数        : ByVal vstrKouteihyoId：調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteStandardKoutei = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_調理工程表] "
    xSql = xSql & "WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteStandardKoutei(default_vbsfunction.asp)")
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
    
    afDeleteStandardKoutei = True
    
End Function

Function afDeleteStandardDetail(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afDeleteStandardDetail
'*  機能概要    : C_調理工程表詳細の削除
'*  引数        : ByVal vstrKouteihyoId：調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteStandardDetail = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_調理工程表詳細] "
    xSql = xSql & "WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteStandardDetail(default_vbsfunction.asp)")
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
    
    afDeleteStandardDetail = True
    
End Function


Function afDeleteHistoryKoutei(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afDeleteHistoryKoutei
'*  機能概要    : C_履歴_調理工程表の削除
'*  引数        : ByVal vstrKouteihyoId：調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteHistoryKoutei = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_履歴_調理工程表] "
    xSql = xSql & "WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteHistoryKoutei(default_vbsfunction.asp)")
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
    
    afDeleteHistoryKoutei = True
    
End Function

Function afDeleteHistoryDetail(ByVal vstrKouteihyoId)
'************************************************************************
'*  関数名      : Function afDeleteHistoryDetail
'*  機能概要    : C_履歴_調理工程表詳細の削除
'*  引数        : ByVal vstrKouteihyoId：調理工程表ID（IN）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteHistoryDetail = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [C_履歴_調理工程表詳細] "
    xSql = xSql & "WHERE "
    xSql = xSql & "   調理工程表ID = ? "
    Call xParameterList.AddNumeric(vstrKouteihyoId, 32, 0)                '調理工程表ID, numeric(32, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteHistoryDetail(default_vbsfunction.asp)")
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
    
    afDeleteHistoryDetail = True
    
End Function


Function afGetNecessityOfExpandRecipe(ByRef rblnExpandRecipe)
'************************************************************************
'*  関数名      : Function afGetNecessityOfExpandRecipe
'*  機能概要    : レシピ展開の処理対象データ有無確認
'*  引数        : ByRef rblnExpandRecipe：レシピ展開要不要（OUT）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetNecessityOfExpandRecipe = False
    rblnExpandRecipe = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    Select Case aplngBaseKouteiKubun
        Case P_CON_KOUTEI_KUBUN_HANSEIHIN
            xSql = xSql & "SELECT * FROM [M_企業食材] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [企業食材CD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 13)           '企業食材CD:Varchar(13)
            xSql = xSql & " AND (EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
            xSql = xSql & " WHERE レシピ.[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & " AND レシピ.[業態CD] = 0"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
            xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
            xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [M_企業食材].[企業CD]"
            xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = 0"
            xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [M_企業食材].[企業食材CD]"
            xSql = xSql & ")"
            xSql = xSql & ")"
            If aplngBaseTenpoCode > 0 Then
                xSql = xSql & " OR EXISTS "
                xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
                xSql = xSql & " WHERE レシピ.[企業CD] = [M_企業食材].[企業CD]"
                xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_企業食材].[企業食材CD]"
                xSql = xSql & " AND レシピ.[店舗CD] = ?"
                xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 1"
                xSql = xSql & " AND レシピ.[新旧区分] IN (0, 2)"
                xSql = xSql & " AND NOT EXISTS "
                xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_半製品] WITH(NOLOCK)"
                xSql = xSql & " WHERE [TMP_レシピ展開_半製品].[企業CD] = [M_企業食材].[企業CD]"
                xSql = xSql & " AND [TMP_レシピ展開_半製品].[店舗CD] = ?"
                xSql = xSql & " AND [TMP_レシピ展開_半製品].[半製品企業食材CD] = [M_企業食材].[企業食材CD]"
                xSql = xSql & ")"
                xSql = xSql & ")"
                Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)        '店舗CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)        '店舗CD:Numeric(4, 0)
            End If
            xSql = xSql & ")"

        Case P_CON_KOUTEI_KUBUN_GYOTAI

            xSql = xSql & "SELECT * FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [業態CD] = ?"
            xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)       '業態CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)           'メニューCD:Varchar(20)
            xSql = xSql & " AND (EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
            xSql = xSql & " WHERE レシピ.[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
            xSql = xSql & " AND レシピ.[業態CD] = [M_ﾒﾆｭｰ].[業態CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
            xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
            xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
            xSql = xSql & " AND [TMP_レシピ展開_メニュー].[業態CD] = [M_ﾒﾆｭｰ].[業態CD]"
            xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = 0"
            xSql = xSql & ")"
            xSql = xSql & ")"
            If aplngBaseTenpoCode > 0 Then
                xSql = xSql & " OR EXISTS "
                xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
                xSql = xSql & " WHERE レシピ.[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
                xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
                xSql = xSql & " AND レシピ.[店舗CD] = ?"
                xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
                xSql = xSql & " AND NOT EXISTS "
                xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
                xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [M_ﾒﾆｭｰ].[企業CD]"
                xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
                xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = ?"
                xSql = xSql & ")"
                xSql = xSql & ")"
                Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)        '店舗CD:Numeric(4, 0)
                Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)        '店舗CD:Numeric(4, 0)
            End If
            xSql = xSql & ")"

        Case P_CON_KOUTEI_KUBUN_TENPO
            xSql = xSql & "SELECT * FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
            xSql = xSql & " WHERE [企業CD] = ?"
            xSql = xSql & " AND [店舗CD] = ?"
            xSql = xSql & " AND [ﾒﾆｭｰCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)        '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)           'メニューCD:Varchar(20)
            xSql = xSql & " AND (EXISTS "
            xSql = xSql & "(SELECT * FROM [M_ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
            xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK) "
            xSql = xSql & "   ON レシピ.企業CD = M_店舗.企業CD "
            xSql = xSql & "  AND レシピ.業態CD = M_店舗.業態CD "
            xSql = xSql & " WHERE レシピ.[企業CD] = [M_店舗ﾒﾆｭｰ].[企業CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
            xSql = xSql & " AND M_店舗.[店舗CD] = ?"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
            xSql = xSql & " AND レシピ.[ﾚｼﾋﾟ区分] = 1" '1:業態･店舗共通
            xSql = xSql & ")"
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)       '店舗CD:Numeric(4, 0)
            xSql = xSql & " OR EXISTS "
            xSql = xSql & "(SELECT * FROM [M_店舗ﾚｼﾋﾟ] AS レシピ WITH(NOLOCK)"
            xSql = xSql & " WHERE レシピ.[企業CD] = [M_店舗ﾒﾆｭｰ].[企業CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
            xSql = xSql & " AND レシピ.[店舗CD] = [M_店舗ﾒﾆｭｰ].[店舗CD]"
            xSql = xSql & " AND レシピ.[ﾒﾆｭｰ区分] = 0"
            xSql = xSql & ")"
            xSql = xSql & ")"
            xSql = xSql & " AND NOT EXISTS "
            xSql = xSql & "(SELECT * FROM [TMP_レシピ展開_メニュー] WITH(NOLOCK)"
            xSql = xSql & " WHERE [TMP_レシピ展開_メニュー].[企業CD] = [M_店舗ﾒﾆｭｰ].[企業CD]"
            xSql = xSql & " AND [TMP_レシピ展開_メニュー].[メニューCD] = [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD]"
            xSql = xSql & " AND [TMP_レシピ展開_メニュー].[店舗CD] = [M_店舗ﾒﾆｭｰ].[店舗CD]"
            xSql = xSql & ")"

    End Select

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetNecessityOfExpandRecipe(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rblnExpandRecipe = True
        afGetNecessityOfExpandRecipe = True
    Case SQL_DATA_NONE
        Call csOutputLogDebug("afGetNecessityOfExpandRecipe(default_vbsfunction.asp)", "【NOTFOUND】", agblnDebugMode)
        rblnExpandRecipe = False
        afGetNecessityOfExpandRecipe = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        rblnExpandRecipe = False
        Set xParameterList = Nothing
    End Select

    Set xParameterList = Nothing
End Function


Function afGetRecipeSetteiTani(ByRef rlngRecipeSetteiTani)
'************************************************************************
'*  関数名      : Function afGetRecipeSetteiTani
'*  機能概要    : レシピマスタから「ﾚｼﾋﾟ区分（レシピ設定単位）」を取得
'*  引数        : ByRef rlngRecipeSetteiTani：ﾚｼﾋﾟ区分（レシピ設定単位））
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetRecipeSetteiTani = False
    
    Set xParameterList = New ParameterList
    'SQL文
    'MEMO：レシピ区分の取得なので「新旧区分（新／共通）」の指定は不要
    xSql = ""
    Select Case aplngBaseKouteiKubun
        Case P_CON_KOUTEI_KUBUN_HANSEIHIN
            xSql = xSql & " SELECT [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] "
            xSql = xSql & " FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
            xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[業態CD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 1 "
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)           'メニューCD:Varchar(20)
            Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)       '業態CD:Numeric(4, 0)
            '半製品の場合、レシピ区分は変動しない前提（3のみが取れる前提）
            xSql = xSql & " ORDER BY [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] DESC"

        Case P_CON_KOUTEI_KUBUN_GYOTAI
            xSql = xSql & " SELECT [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] "
            xSql = xSql & " FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
            xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[業態CD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0 "
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)           'メニューCD:Varchar(20)
            Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)       '業態CD:Numeric(4, 0)
            '業態の場合はレシピ区分が小さい値を優先する
            xSql = xSql & " ORDER BY [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] ASC"

        Case P_CON_KOUTEI_KUBUN_TENPO
            xSql = xSql & " SELECT "
            xSql = xSql & "    2 AS ﾚｼﾋﾟ区分 "
            xSql = xSql & "  , 1 AS 優先順位 "
            xSql = xSql & " FROM [M_店舗ﾚｼﾋﾟ] WITH(NOLOCK) "
            xSql = xSql & " WHERE [M_店舗ﾚｼﾋﾟ].[企業CD] = ? "
            xSql = xSql & "   AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ? "
            xSql = xSql & "   AND [M_店舗ﾚｼﾋﾟ].[店舗CD] = ? "
            xSql = xSql & "   AND [M_店舗ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0 "
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)           'メニューCD:Varchar(20)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)        '店舗CD:Numeric(4, 0)
            xSql = xSql & " UNION ALL "
            xSql = xSql & " SELECT "
            xSql = xSql & "    [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] "
            xSql = xSql & "  , 2 AS 優先順位 "
            xSql = xSql & " FROM [M_ﾚｼﾋﾟ] WITH(NOLOCK) "
            xSql = xSql & " WHERE [M_ﾚｼﾋﾟ].[企業CD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰCD] = ? "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾒﾆｭｰ区分] = 0 "
            xSql = xSql & "   AND [M_ﾚｼﾋﾟ].[ﾚｼﾋﾟ区分] = 1 "
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)           'メニューCD:Varchar(20)
            '店舗の場合はM_店舗ﾚｼﾋﾟ優先で、次がレシピ区分が大きいものを優先
            xSql = xSql & " ORDER BY"
            xSql = xSql & "   優先順位 ASC, ﾚｼﾋﾟ区分 DESC"
    End Select

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetRecipeSetteiTani(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rlngRecipeSetteiTani = CLng(xDBResult.RecordTbl(0, 0))
        afGetRecipeSetteiTani = True
    Case SQL_DATA_NONE
        Call csOutputLogDebug("afGetRecipeSetteiTani(default_vbsfunction.asp)", "【NOTFOUND】", agblnDebugMode)
        'データ無し時は、それぞれ設定値が異なる
        Select Case aplngBaseKouteiKubun
            Case P_CON_KOUTEI_KUBUN_HANSEIHIN
                rlngRecipeSetteiTani = 3            '3：企業
            Case P_CON_KOUTEI_KUBUN_GYOTAI
                rlngRecipeSetteiTani = 0            '0：業態
            Case P_CON_KOUTEI_KUBUN_TENPO
                rlngRecipeSetteiTani = 2            '2：店舗
        End Select
        afGetRecipeSetteiTani = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
    End Select

    Set xParameterList = Nothing
End Function

Function afInsertWMRecipeExpandTarget()
'************************************************************************
'*  関数名      : afInsertWMRecipeExpandTarget
'*  機能概要    : [WM_ﾚｼﾋﾟ展開対象]への登録処理(DELETE-INSERT)
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afInsertWMRecipeExpandTarget = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_ﾚｼﾋﾟ展開対象] "
    xSql = xSql & " WHERE [SESSIONID] = ? "
    xSql = xSql & " AND [作成日時] = ? "
    Call xParameterList.AddVarchar(Session.SessionID, 20)                   'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)                 '作成日時, varchar(19)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWMRecipeExpandTarget(default_vbsfunction.asp)")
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

    xSql = ""
    xSql = xSql & "INSERT INTO [WM_ﾚｼﾋﾟ展開対象] "
    xSql = xSql & "([SESSIONID] "
    xSql = xSql & ",[作成日時] "
    xSql = xSql & ",[企業CD] "
    xSql = xSql & ",[業態CD] "
    xSql = xSql & ",[店舗CD] "
    xSql = xSql & ",[メニューCD] "
    xSql = xSql & ",[メニュー区分] "
    xSql = xSql & ",[事前登録フラグ] "
    xSql = xSql & ") VALUES  "
    xSql = xSql & "(? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",? "
    xSql = xSql & ",1 "
    xSql = xSql & ") "
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'セッションID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)        '企業CD:Numeric(8, 0)
    Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)       '業態CD:Numeric(4, 0)
    Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)        '店舗CD:Numeric(4, 0)
    Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)           'メニューCD:Varchar(20)
    Call xParameterList.AddNumeric(aplngBaseMenuKubun, 1, 0)        'メニュー区分:Numeric(1, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWMRecipeExpandTarget(default_vbsfunction.asp)")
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
    
    afInsertWMRecipeExpandTarget = True
End Function

Function afExpandRecipe()
'************************************************************************
'*  関数名      : Function afExpandRecipe
'*  機能概要    : レシピ展開実行
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xObjRecipe
    Dim xResult
    Dim xMessage
    Dim xstrGyotaiCode
    Dim xstrTenpoCode
    
    afExpandRecipe = False
    
    On Error Resume Next 'Require 'On Error Resume Next' for ExpandRecipe_Menu

    Set xObjRecipe = Server.CreateObject(P_CON_COM_NAME_RECIPE)
    If err <> 0 Then
        xMessage = "【CreateObjectエラー】Server.CreateObject(""{P_CON_COM_NAME_RECIPE}"")"
        xMessage = Replace(xMessage, "{P_CON_COM_NAME_RECIPE}", P_CON_COM_NAME_RECIPE)
        Call csWriteErrorLog("afExpandRecipe(default_vbsfunction.asp)", xMessage)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End If

    Call xObjRecipe.Initialize(DB_CONNECTSTRING_MSSQL)
    If err <> 0 Then
        xMessage = "【Initializeエラー】xObjRecipe.Initialize(""{DB_CONNECTSTRING_MSSQL}"")"
        xMessage = Replace(xMessage, "{DB_CONNECTSTRING_MSSQL}", DB_CONNECTSTRING_MSSQL)
        Call csWriteErrorLog("afExpandRecipe(default_vbsfunction.asp)", xMessage)
        Exit Function
    End If

    Call xObjRecipe.InitializeLogSetting(Server.MapPath("/errlog/"), agblnDebugMode)
    If err <> 0 Then
        xMessage = "【InitializeLogSettingエラー】xObjRecipe.InitializeLogSetting(""{vLogFolder}"", {vDebugMode})"
        xMessage = Replace(xMessage, "{vLogFolder}", Server.MapPath("/errlog/"))
        xMessage = Replace(xMessage, "{vDebugMode}", agblnDebugMode)
        Call csWriteErrorLog("afExpandRecipe(default_vbsfunction.asp)", xMessage)
        Exit Function
    End If

    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then
        '半製品レシピ展開実行
        Call csOutputLogDebug("afExpandRecipe(default_vbsfunction.asp)", "半製品レシピ展開", agblnDebugMode)
        xMessage = "xObjRecipe.ExpandRecipe_Hanseihin(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vTenpoCode}, ""{vKigyoShokuzaiCode}"")"
        xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
        xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
        xMessage = Replace(xMessage, "{vKigyoCode}", aplngBaseKigyoCode)
        xMessage = Replace(xMessage, "{vTenpoCode}", aplngBaseTenpoCode)
        xMessage = Replace(xMessage, "{vKigyoShokuzaiCode}", apstrBaseMenuCode)
        Call csOutputLogDebug("afExpandRecipe(default_vbsfunction.asp)", xMessage, agblnDebugMode)
        xResult = xObjRecipe.ExpandRecipe_Hanseihin(Session.SessionID, apstrWorkCreateDate, aplngBaseKigyoCode, aplngBaseTenpoCode, apstrBaseMenuCode)
    Else
        'メニューレシピ展開実行
        Call csOutputLogDebug("afExpandRecipe(default_vbsfunction.asp)", "業態／店舗レシピ展開", agblnDebugMode)
        '業態CD、店舗CDは0以下の場合は空文字に置き換え
        xstrGyotaiCode = cfIIf(aplngBaseGyotaiCode > 0, CStr(aplngBaseGyotaiCode), "")
        xstrTenpoCode = cfIIf(aplngBaseTenpoCode > 0, CStr(aplngBaseTenpoCode), "")
        xMessage = "xObjRecipe.ExpandRecipe_Menu(""{vSessionId}"", ""{vCreateDate}"", {vKigyoCode}, {vGyotaiCode}, {vTenpoCode}, ""{vMenuCode}"")"
        xMessage = Replace(xMessage, "{vSessionId}", Session.SessionID)
        xMessage = Replace(xMessage, "{vCreateDate}", apstrWorkCreateDate)
        xMessage = Replace(xMessage, "{vKigyoCode}", aplngBaseKigyoCode)
        xMessage = Replace(xMessage, "{vGyotaiCode}", xstrGyotaiCode)
        xMessage = Replace(xMessage, "{vTenpoCode}", xstrTenpoCode)
        xMessage = Replace(xMessage, "{vMenuCode}", apstrBaseMenuCode)
        Call csOutputLogDebug("afExpandRecipe(default_vbsfunction.asp)", xMessage, agblnDebugMode)
        xResult = xObjRecipe.ExpandRecipe_Menu(Session.SessionID, apstrWorkCreateDate, aplngBaseKigyoCode, xstrGyotaiCode, xstrTenpoCode, apstrBaseMenuCode)
    End If

    If err <> 0 Or xResult <> 0 Then
        xMessage = "【レシピ展開エラー:" & xResult & "】" & xMessage
        Call csWriteErrorLog("afExpandRecipe(default_vbsfunction.asp)", xMessage)
        Call csOutputLogDebug("afExpandRecipe(default_vbsfunction.asp)", xMessage, agblnDebugMode)
        aplngResultCode = G_CON_RESULT_CODE_NG
        Set xObjRecipe = Nothing
        Exit Function
    End If
    Set xObjRecipe = Nothing
    On Error GoTo 0

    afExpandRecipe = True
    
End Function


Function afGetMenuInformation()
'************************************************************************
'*  関数名      : Function afGetMenuInformation
'*  機能概要    : Viewからメニューの情報を取得する
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xstrViewPostfix
    
    afGetMenuInformation = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "    MAIN_VIEW.[メニューCD] "
    xSql = xSql & "  , ISNULL(MAIN_VIEW.[メニュー名称], '') AS メニュー名称 "
    xSql = xSql & "  , ISNULL(MAIN_VIEW.[開始日], '') AS 開始日 "
    xSql = xSql & "  , ISNULL(MAIN_VIEW.[終了日], '') AS 終了日 "
    Select Case aplngBaseKouteiKubun
        Case P_CON_KOUTEI_KUBUN_HANSEIHIN
            xSql = xSql & "  , ISNULL(CONVERT(VARCHAR, MAIN_VIEW.[売価]), '') AS 売価 "
            xSql = xSql & "  , ISNULL(CONVERT(VARCHAR, MAIN_VIEW.[原価]), 0) AS 原価 "
            xSql = xSql & "  , ISNULL(CONVERT(VARCHAR, MAIN_VIEW.[原価率]), '') AS 原価率 "
        Case P_CON_KOUTEI_KUBUN_GYOTAI, P_CON_KOUTEI_KUBUN_TENPO
            xSql = xSql & "  , MAIN_VIEW.[売価] "
            xSql = xSql & "  , CASE WHEN MAIN_VIEW.[新旧区分] = 0 "
            xSql = xSql & "         THEN CASE WHEN (? = " & G_CON_TAX_HYOJI_KUBUN_INCLUDE & "  AND メニューマスタ.[消費税区分] = 0) OR (? = " & G_CON_TAX_HYOJI_KUBUN_EXCLUDE & " AND メニューマスタ.[消費税区分] = 1) "
            Call xParameterList.AddNumeric(aplngBaseZeihyojiKubun, 1, 0)           '税表示区分
            Call xParameterList.AddNumeric(aplngBaseZeihyojiKubun, 1, 0)           '税表示区分
            xSql = xSql & "              THEN MAIN_VIEW.[原価]"
            If aplngBaseZeihyojiKubun = G_CON_TAX_HYOJI_KUBUN_EXCLUDE Then
                xSql = xSql & "               - "
            Else
                xSql = xSql & "               + "
            End If
            xSql = xSql & "                   dbo.fn_金額計算_単価消費税取得(MAIN_VIEW.[原価],メニューマスタ.[消費税率],メニューマスタ.[消費税区分],1)"
            xSql = xSql & "              ELSE MAIN_VIEW.[原価] "
            xSql = xSql & "         END "
            xSql = xSql & "     ELSE CASE WHEN (? = " & G_CON_TAX_HYOJI_KUBUN_INCLUDE & "  AND メニューマスタ.[新消費税区分] = 0) OR (? = " & G_CON_TAX_HYOJI_KUBUN_EXCLUDE & " AND メニューマスタ.[新消費税区分] = 1) "
            Call xParameterList.AddNumeric(aplngBaseZeihyojiKubun, 1, 0)           '税表示区分
            Call xParameterList.AddNumeric(aplngBaseZeihyojiKubun, 1, 0)           '税表示区分
            xSql = xSql & "              THEN MAIN_VIEW.[原価]"
            If aplngBaseZeihyojiKubun = G_CON_TAX_HYOJI_KUBUN_EXCLUDE Then
                xSql = xSql & "               - "
            Else
                xSql = xSql & "               + "
            End If
            xSql = xSql & "                   dbo.fn_金額計算_単価消費税取得(MAIN_VIEW.[原価],メニューマスタ.[新消費税率],メニューマスタ.[新消費税区分],1)"
            xSql = xSql & "              ELSE MAIN_VIEW.[原価] "
            xSql = xSql & "          END "
            xSql = xSql & "     END AS 原価"
            xSql = xSql & "  , MAIN_VIEW.[原価率] "
    End Select
    xSql = xSql & "  , MAIN_VIEW.[新旧区分] "
    xSql = xSql & "  , [M_企業].[企業CD] "
    xSql = xSql & "  , [M_企業].[企業名称] "
    xSql = xSql & "  , ISNULL([M_単位].[単位名称], '') AS 単位名称 "
    Select Case aplngBaseKouteiKubun
        Case P_CON_KOUTEI_KUBUN_HANSEIHIN
            xSql = xSql & "  , 0 AS [業態CD] "
            xSql = xSql & "  , '' AS [業態名称] "
            xSql = xSql & "  , 0 AS [店舗CD] "
            xSql = xSql & "  , '' AS [店舗名称] "
            xSql = xSql & "  FROM [VC_調理工程_メニュー_半製品] MAIN_VIEW WITH(NOLOCK) "
        Case P_CON_KOUTEI_KUBUN_GYOTAI
            xSql = xSql & "  , [M_業態].[業態CD] "
            xSql = xSql & "  , [M_業態].[業態名称] "
            xSql = xSql & "  , 0 AS [店舗CD] "
            xSql = xSql & "  , '' AS [店舗名称] "
            xSql = xSql & "  FROM [VC_調理工程_メニュー_業態メニュー] MAIN_VIEW WITH(NOLOCK) "
            xSql = xSql & "  INNER JOIN [M_業態] WITH(NOLOCK) "
            xSql = xSql & "    ON  MAIN_VIEW.[企業CD] = [M_業態].[企業CD] "
            xSql = xSql & "    AND MAIN_VIEW.[業態CD] = [M_業態].[業態CD] "
            xSql = xSql & "  LEFT JOIN ( "
            xSql = xSql & "     SELECT  "
            xSql = xSql & "        [企業CD]"
            xSql = xSql & "      , [業態CD]"
            xSql = xSql & "      , [ﾒﾆｭｰCD]"
            xSql = xSql & "      , [消費税区分]"
            xSql = xSql & "      , (" & afGetZeiritsuSQL("[消費税率区分]") & ") AS 消費税率 "
            xSql = xSql & "      , [新消費税区分]"
            xSql = xSql & "      , (" & afGetZeiritsuSQL("[新消費税率区分]") & ") AS 新消費税率 "
            xSql = xSql & "     FROM [M_ﾒﾆｭｰ] WITH(NOLOCK) "
            xSql = xSql & "     INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
            xSql = xSql & "     ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
            xSql = xSql & "  ) AS メニューマスタ"
            xSql = xSql & "  ON  MAIN_VIEW.[企業CD] = メニューマスタ.[企業CD] "
            xSql = xSql & "  AND MAIN_VIEW.[業態CD] = メニューマスタ.[業態CD] "
            xSql = xSql & "  AND MAIN_VIEW.[ﾒﾆｭｰCD] = メニューマスタ.[ﾒﾆｭｰCD] "
       Case P_CON_KOUTEI_KUBUN_TENPO
            xSql = xSql & "  , 0 AS [業態CD] "
            xSql = xSql & "  , '' AS [業態名称] "
            xSql = xSql & "  , [M_店舗].[店舗CD] "
            xSql = xSql & "  , [M_店舗].[店舗名称] "
            xSql = xSql & "  FROM [VC_調理工程_メニュー_店舗メニュー] MAIN_VIEW WITH(NOLOCK) "
            xSql = xSql & "  INNER JOIN [M_店舗] WITH(NOLOCK) "
            xSql = xSql & "    ON  MAIN_VIEW.[企業CD] = [M_店舗].[企業CD] "
            xSql = xSql & "    AND MAIN_VIEW.[店舗CD] = [M_店舗].[店舗CD] "
            xSql = xSql & "  LEFT JOIN ( "
            xSql = xSql & "     SELECT  "
            xSql = xSql & "        [企業CD]"
            xSql = xSql & "      , [店舗CD]"
            xSql = xSql & "      , [ﾒﾆｭｰCD]"
            xSql = xSql & "      , [消費税区分]"
            xSql = xSql & "      , (" & afGetZeiritsuSQL("[消費税率区分]") & ") AS 消費税率 "
            xSql = xSql & "      , [新消費税区分]"
            xSql = xSql & "      , (" & afGetZeiritsuSQL("[新消費税率区分]") & ") AS 新消費税率 "
            xSql = xSql & "     FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK) "
            xSql = xSql & "     INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
            xSql = xSql & "     ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
            xSql = xSql & "  ) AS メニューマスタ"
            xSql = xSql & "  ON  MAIN_VIEW.[企業CD] = メニューマスタ.[企業CD] "
            xSql = xSql & "  AND MAIN_VIEW.[店舗CD] = メニューマスタ.[店舗CD] "
            xSql = xSql & "  AND MAIN_VIEW.[ﾒﾆｭｰCD] = メニューマスタ.[ﾒﾆｭｰCD] "
   End Select
    xSql = xSql & "  INNER JOIN [M_企業] WITH(NOLOCK) "
    xSql = xSql & "    ON  MAIN_VIEW.[企業CD] = [M_企業].[企業CD] "
    xSql = xSql & "  LEFT JOIN [M_企業食材] WITH(NOLOCK) "
    xSql = xSql & "    ON  MAIN_VIEW.[企業CD] = [M_企業食材].[企業CD] "
    xSql = xSql & "    AND MAIN_VIEW.[メニューCD] = [M_企業食材].[企業食材CD] "
    xSql = xSql & "  LEFT  JOIN [M_単位] WITH(NOLOCK) "
    xSql = xSql & "    ON  [M_企業食材].[本部在庫単位] = [M_単位].[単位CD] "
    xSql = xSql & "  WHERE "
    xSql = xSql & "    MAIN_VIEW.[新旧区分] = ? "
    xSql = xSql & "    AND MAIN_VIEW.[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngBaseNewOldKubun, 1, 0)          '新旧区分:Numeric(1, 0)
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
    Select Case aplngBaseKouteiKubun
        Case P_CON_KOUTEI_KUBUN_HANSEIHIN
            xSql = xSql & "    AND MAIN_VIEW.[企業食材CD] = ? "
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)       'メニューCD:varchar(20)
        Case P_CON_KOUTEI_KUBUN_GYOTAI
            xSql = xSql & "    AND MAIN_VIEW.[業態CD] = ? "
            xSql = xSql & "    AND MAIN_VIEW.[メニューCD] = ? "
            Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)   '業態CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)       'メニューCD:varchar(20)
        Case P_CON_KOUTEI_KUBUN_TENPO
            xSql = xSql & "    AND MAIN_VIEW.[店舗CD] = ? "
            xSql = xSql & "    AND MAIN_VIEW.[メニューCD] = ? "
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)    '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)       'メニューCD:varchar(20)
    End Select

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMenuInformation(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '正常時、カウント>1ならエラー
        If xDBResult.RecordCnt > 1 Then
            Call csOutputSqlLogError_Param("afGetMenuInformation(default_vbsfunction.asp):メニューが１つに絞り込めません", xSql, xParameterList)
            Set xParameterList = Nothing
            Exit Function
        End If
        'カウントが1なら処理続行

    Case SQL_DATA_NONE
        'NOTFOUND（メニュー無し）時はエラー
        Call csOutputLogDebug("afGetMenuInformation(default_vbsfunction.asp)", "メニュー【NOTFOUND】", agblnDebugMode)
        Call csOutputSqlLogError_Param("afGetMenuInformation(default_vbsfunction.asp):メニュー【NOTFOUND】", xSql, xParameterList)
        Set xParameterList = Nothing
        Exit Function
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

    '取得した値をDictionaryに保存
    Set apDicInitialValuesMenu = CreateObject("Scripting.Dictionary")
    apDicInitialValuesMenu.Add "メニューCD",   xDBResult.RecordTbl(0, 0)
    apDicInitialValuesMenu.Add "メニュー名称", xDBResult.RecordTbl(1, 0)
    apDicInitialValuesMenu.Add "開始日",       xDBResult.RecordTbl(2, 0)
    apDicInitialValuesMenu.Add "終了日",       xDBResult.RecordTbl(3, 0)
    apDicInitialValuesMenu.Add "売価",         xDBResult.RecordTbl(4, 0)
    apDicInitialValuesMenu.Add "原価",         xDBResult.RecordTbl(5, 0)
    apDicInitialValuesMenu.Add "原価率",       xDBResult.RecordTbl(6, 0)
    apDicInitialValuesMenu.Add "新旧区分",     xDBResult.RecordTbl(7, 0)
    apDicInitialValuesMenu.Add "企業CD",       xDBResult.RecordTbl(8, 0)
    apDicInitialValuesMenu.Add "企業名称",     xDBResult.RecordTbl(9, 0)
    apDicInitialValuesMenu.Add "単位名称",     xDBResult.RecordTbl(10, 0)
    apDicInitialValuesMenu.Add "業態CD",       xDBResult.RecordTbl(11, 0)
    apDicInitialValuesMenu.Add "業態名称",     xDBResult.RecordTbl(12, 0)
    apDicInitialValuesMenu.Add "店舗CD",       xDBResult.RecordTbl(13, 0)
    apDicInitialValuesMenu.Add "店舗名称",     xDBResult.RecordTbl(14, 0)

    afGetMenuInformation = True
End Function


Function afGetBaseDateForRecipeInfo(ByRef rstrBaseDate)
'************************************************************************
'*  関数名      : Function afGetBaseDateForRecipeInfo
'*  機能概要    : レシピの基準日取得
'*  引数        : rstrBaseDate：基準日（OUT）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetBaseDateForRecipeInfo = False

    Set xParameterList = New ParameterList
    xSql = ""
    Select Case aplngBaseKouteiKubun
        Case P_CON_KOUTEI_KUBUN_HANSEIHIN
            xSql = xSql & "SELECT "
            Select Case aplngBaseNewOldKubun
                Case P_CON_NEWOLD_KUBUN_OLD, P_CON_NEWOLD_KUBUN_COMMON
                    xSql = xSql & " CASE"
                    xSql = xSql & " WHEN 半製品取扱開始日 > CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN 半製品取扱開始日"
                    xSql = xSql & " WHEN 新半製品開始日 <= CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN CONVERT(varchar, DATEADD(DAY,-1,新半製品開始日), 111)"
                    xSql = xSql & " WHEN 半製品取扱終了日 < CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN 半製品取扱終了日"
                    xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " END AS 基準日"
                Case P_CON_NEWOLD_KUBUN_NEW
                    xSql = xSql & " CASE"
                    xSql = xSql & " WHEN 新半製品開始日 > CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN 新半製品開始日"
                    xSql = xSql & " WHEN 半製品取扱終了日 < CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN 半製品取扱終了日"
                    xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " END AS 基準日"
            End Select
            xSql = xSql & " FROM [M_企業食材] WITH(NOLOCK)"
            xSql = xSql & " WHERE "
            xSql = xSql & "     [M_企業食材].[企業CD] = ?"
            xSql = xSql & " AND [M_企業食材].[企業食材CD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)

        Case P_CON_KOUTEI_KUBUN_GYOTAI
            xSql = xSql & "SELECT "
            Select Case aplngBaseNewOldKubun
                Case P_CON_NEWOLD_KUBUN_OLD, P_CON_NEWOLD_KUBUN_COMMON
                    xSql = xSql & " CASE"
                    xSql = xSql & " WHEN [予約日] > CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [予約日]"
                    xSql = xSql & " WHEN [新予約日] <= CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN CONVERT(varchar, DATEADD(DAY,-1,[新予約日]), 111)"
                    xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [終了日]"
                    xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " END AS 基準日"
                Case P_CON_NEWOLD_KUBUN_NEW
                    xSql = xSql & " CASE"
                    xSql = xSql & " WHEN [新予約日] > CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [新予約日]"
                    xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [終了日]"
                    xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " END AS 基準日"
            End Select
            xSql = xSql & " FROM [M_ﾒﾆｭｰ] WITH(NOLOCK)"
            xSql = xSql & " WHERE "
            xSql = xSql & "     [M_ﾒﾆｭｰ].[企業CD] = ?"
            xSql = xSql & " AND [M_ﾒﾆｭｰ].[業態CD] = ?"
            xSql = xSql & " AND [M_ﾒﾆｭｰ].[ﾒﾆｭｰCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)           '業態CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)

        Case P_CON_KOUTEI_KUBUN_TENPO
            xSql = xSql & "SELECT "
            Select Case aplngBaseNewOldKubun
                Case P_CON_NEWOLD_KUBUN_OLD, P_CON_NEWOLD_KUBUN_COMMON
                    xSql = xSql & " CASE"
                    xSql = xSql & " WHEN [予約日] > CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [予約日]"
                    xSql = xSql & " WHEN [新予約日] <= CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN CONVERT(varchar, DATEADD(DAY,-1,[新予約日]), 111)"
                    xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [終了日]"
                    xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " END AS 基準日"
                Case P_CON_NEWOLD_KUBUN_NEW
                    xSql = xSql & " CASE"
                    xSql = xSql & " WHEN [新予約日] > CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [新予約日]"
                    xSql = xSql & " WHEN [終了日] < CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " THEN [終了日]"
                    xSql = xSql & " ELSE CONVERT(varchar, GETDATE(), 111)"
                    xSql = xSql & " END AS 基準日"
            End Select
            xSql = xSql & " FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK)"
            xSql = xSql & " WHERE "
            xSql = xSql & "     [M_店舗ﾒﾆｭｰ].[企業CD] = ?"
            xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[店舗CD] = ?"
            xSql = xSql & " AND [M_店舗ﾒﾆｭｰ].[ﾒﾆｭｰCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)

    End Select
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetBaseDateForRecipeInfo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '基準日設定
        rstrBaseDate = xDBResult.RecordTbl(0, 0)
        afGetBaseDateForRecipeInfo = True
    Case Else
        'SQL_NG,SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

End Function


Function afGetRecipeListForRecipeInfo(ByVal vstrBaseDate)
'************************************************************************
'*  関数名      : Function afGetRecipeListForRecipeInfo
'*  機能概要    : レシピViewの情報取得
'*  引数        : vstrBaseDate：基準日
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 16.12.16 食材使用量は0の場合空文字に変換する by 吉村
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xObjArgument

    afGetRecipeListForRecipeInfo = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " 企業食材CD"
    xSql = xSql & ",企業食材名称"
    xSql = xSql & ",仕入先名称"
    xSql = xSql & ",SUM(食材使用量) AS 食材使用量"
    xSql = xSql & ",食材調理単位"
    xSql = xSql & ",食材単価"
    xSql = xSql & ",SUM(食材金額) AS 食材金額"
    xSql = xSql & ",食材廃棄率"
    xSql = xSql & ",食材歩留率"
    xSql = xSql & ",規格"
    xSql = xSql & ",自社管理項目"
    xSql = xSql & ",食材備考"
    xSql = xSql & ",0 AS ソート用"
    xSql = xSql & " FROM ("

    '集計前（金額計算後）のSELECT
    xSql = xSql & " SELECT"
    xSql = xSql & " 金額計算前.企業食材CD"
    xSql = xSql & ",金額計算前.企業食材名称"
    xSql = xSql & ",仕入先名称 "
    xSql = xSql & ",食材使用量 * ? AS 食材使用量"
    Call xParameterList.AddNumeric(apcurMasterAmount, 9, 3)               'レシピ登録量:numeric(9, 3)

    xSql = xSql & ",食材調理単位 "
    xSql = xSql & ",CASE WHEN (? = " & G_CON_TAX_HYOJI_KUBUN_INCLUDE & " AND 金額計算前.[消費税区分]  = 0) OR (? = " & G_CON_TAX_HYOJI_KUBUN_EXCLUDE & " AND 金額計算前.[消費税区分] = 1) "
    Call xParameterList.AddNumeric(aplngBaseZeihyojiKubun, 1, 0)           '税表示区分
    Call xParameterList.AddNumeric(aplngBaseZeihyojiKubun, 1, 0)           '税表示区分
    xSql = xSql & "      THEN 食材単価 "
    If aplngBaseZeihyojiKubun = G_CON_TAX_HYOJI_KUBUN_EXCLUDE Then
        xSql = xSql & "         - "
    Else
        xSql = xSql & "         + "
    End If
    xSql = xSql & "         dbo.fn_金額計算_単価消費税取得(食材単価,金額計算前.[消費税率],金額計算前.[消費税区分],1)"
    xSql = xSql & "      ELSE 食材単価"
    xSql = xSql & " END AS 食材単価"
    xSql = xSql & ",ISNULL(食材単価 * ? * 食材使用量 * 100000000 / NULLIF(食材歩留率 * ISNULL(上位半製品1歩留率,100) * ISNULL(上位半製品2歩留率,100) * ISNULL(上位半製品3歩留率,100), 0), 0) AS 食材金額"
    Call xParameterList.AddNumeric(apcurMasterAmount, 9, 3)               'レシピ登録量:numeric(9, 3)

    xSql = xSql & ",食材廃棄率 "
    xSql = xSql & ",食材歩留率 "
    xSql = xSql & ",金額計算前.規格 "
    xSql = xSql & ",金額計算前.自社管理項目 "
    xSql = xSql & ",食材備考"
    xSql = xSql & " FROM ("

    '金額計算前のSELECT
    xSql = xSql & " SELECT "
    xSql = xSql & " VIEW_BASE.企業食材CD"
    xSql = xSql & ",VIEW_BASE.企業CD"
    xSql = xSql & ",VIEW_BASE.半製品区分"
    xSql = xSql & ",VIEW_BASE.企業食材名称"
    xSql = xSql & ",CASE WHEN VIEW_BASE.[新仕入先開始日] <= ? THEN VIEW_BASE.[新仕入先名称] ELSE VIEW_BASE.[旧仕入先名称] END AS 仕入先名称"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & ",VIEW_BASE.食材使用量"
    xSql = xSql & ",VIEW_BASE.食材調理単位"
    xSql = xSql & ",ISNULL((CASE VIEW_BASE.[半製品区分]"
    xSql = xSql & " WHEN 0 THEN"
    xSql = xSql & " CASE WHEN VIEW_BASE.[新仕入先開始日] <= ?"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & " THEN CASE WHEN VIEW_BASE.[新仕入先新単価開始日] <= ? THEN VIEW_BASE.[新仕入先新売価] ELSE VIEW_BASE.[新仕入先旧売価] END"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & " ELSE CASE WHEN VIEW_BASE.[旧仕入先新単価開始日] <= ? THEN VIEW_BASE.[旧仕入先新売価] ELSE VIEW_BASE.[旧仕入先旧売価] END"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & " END"
    xSql = xSql & " WHEN 1 THEN"
    xSql = xSql & " CASE WHEN VIEW_BASE.[新半製品開始日] <= ? THEN VIEW_BASE.[新半製品原価] ELSE VIEW_BASE.[旧半製品原価] END"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & " END "
    xSql = xSql & " * "
    xSql = xSql & " (CASE WHEN VIEW_BASE.[新振替単価開始日] <= ? THEN VIEW_BASE.[新振替単価乗算係数] ELSE VIEW_BASE.[旧振替単価乗算係数] END)"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新振替単価開始日:varchar(10)
    xSql = xSql & " + "
    xSql = xSql & " (CASE WHEN VIEW_BASE.[新振替単価開始日] <= ? THEN VIEW_BASE.[新振替単価加算係数] ELSE VIEW_BASE.[旧振替単価加算係数] END)"
    xSql = xSql & ") / NULLIF(VIEW_BASE.[調理倍率], 0) , 0) AS 食材単価"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新振替単価開始日:varchar(10)
    xSql = xSql & ",VIEW_BASE.調理倍率"
    xSql = xSql & ",VIEW_BASE.食材廃棄率"
    xSql = xSql & ",VIEW_BASE.食材歩留率"
    xSql = xSql & ",CASE WHEN VIEW_BASE.[新仕入先開始日] <= ? THEN VIEW_BASE.[新仕入先規格] ELSE VIEW_BASE.[旧仕入先規格] END AS 規格"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & ",VIEW_BASE.自社管理項目"
    xSql = xSql & ",CASE WHEN VIEW_BASE.[新仕入先開始日] <= ? THEN VIEW_BASE.[新仕入先備考] ELSE VIEW_BASE.[旧仕入先備考] END AS 食材備考"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & ",100 - 上位半製品1.[廃棄率] AS 上位半製品1歩留率"
    xSql = xSql & ",100 - 上位半製品2.[廃棄率] AS 上位半製品2歩留率"
    xSql = xSql & ",100 - 上位半製品3.[廃棄率] AS 上位半製品3歩留率"
    xSql = xSql & ",CASE WHEN [使用食材].[新消費税区分開始日] <> '9999/99/99' "
    xSql = xSql & "      THEN CASE WHEN [使用食材].[新消費税区分開始日] <= ? "
    Call xParameterList.AddVarchar(vstrBaseDate, 10)	'対象日
    xSql = xSql & "                THEN [使用食材].[新消費税区分] "
    xSql = xSql & "                ELSE [使用食材].[消費税区分] "
    xSql = xSql & "           END "
    xSql = xSql & "      ELSE [使用食材].[消費税区分] "
    xSql = xSql & " END AS 消費税区分 "
    xSql = xSql & ",(CASE WHEN [使用食材].[消費税率区分] = 1"
    xSql = xSql & "       THEN "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= ? "
    Call xParameterList.AddVarchar(vstrBaseDate, 10)	'対象日
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] "
    xSql = xSql & "             WHEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税開始日] <= ? "
    Call xParameterList.AddVarchar(vstrBaseDate, 10)	'対象日
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & "       ELSE "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= ? "
    Call xParameterList.AddVarchar(vstrBaseDate, 10)	'対象日
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] "
    xSql = xSql & "             ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & " END "
    xSql = xSql & ") AS 消費税率"

    'メインのVIEW（VIEW_BASE）の選定
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        xSql = xSql & " FROM [VC_調理工程_レシピ展開_半製品_企業用] VIEW_BASE WITH(NOLOCK) "
    Else
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & " FROM [VC_調理工程_レシピ展開_メニュー_業態用] VIEW_BASE WITH(NOLOCK) "
        Else
            xSql = xSql & " FROM [VC_調理工程_レシピ展開_メニュー_店舗用] VIEW_BASE WITH(NOLOCK) "
        End If
    End If

    '上位半製品1～3のLEFTJOIN
    xSql = xSql & " LEFT JOIN [M_企業食材] AS 上位半製品1 WITH(NOLOCK)"
    xSql = xSql & " ON 上位半製品1.[企業CD] = VIEW_BASE.[企業CD]"
    xSql = xSql & " AND 上位半製品1.[企業食材CD] = VIEW_BASE.[上位半製品CD1]"
    xSql = xSql & " LEFT JOIN [M_企業食材] AS 上位半製品2 WITH(NOLOCK)"
    xSql = xSql & " ON 上位半製品2.[企業CD] = VIEW_BASE.[企業CD]"
    xSql = xSql & " AND 上位半製品2.[企業食材CD] = VIEW_BASE.[上位半製品CD2]"
    xSql = xSql & " LEFT JOIN [M_企業食材] AS 上位半製品3 WITH(NOLOCK)"
    xSql = xSql & " ON 上位半製品3.[企業CD] = VIEW_BASE.[企業CD]"
    xSql = xSql & " AND 上位半製品3.[企業食材CD] = VIEW_BASE.[上位半製品CD3]"

    If aplngBaseTenpoCode = 0  Then
        xSql = xSql & " LEFT JOIN [M_企業食材] WITH(NOLOCK)"
        xSql = xSql & " ON [M_企業食材].[企業CD] = VIEW_BASE.[企業CD] "
        xSql = xSql & " AND [M_企業食材].[企業食材CD] = VIEW_BASE.[企業食材CD] "
        xSql = xSql & " LEFT JOIN [M_業者企業食材]  AS 使用食材 WITH(NOLOCK)"
        xSql = xSql & " ON 使用食材.[食材ID] = (CASE WHEN CONVERT(VARCHAR, GETDATE(), 111) >= [M_企業食材].[新仕入先開始日] THEN [M_企業食材].[新食材ID]  ELSE [M_企業食材].[旧食材ID] END)"
    Else
        Set xObjArgument = New Argument_TenpoShiyoShokuzai
        xObjArgument.Select_KigyoItem = True
        xObjArgument.Select_ShiiresakiItem = True
        xSql = xSql & " LEFT JOIN (" & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS 使用食材"
        xSql = xSql & " ON 使用食材.[企業CD] = VIEW_BASE.[企業CD]"
        xSql = xSql & " AND 使用食材.[企業食材CD] = VIEW_BASE.[企業食材CD]"
        xSql = xSql & " AND 使用食材.[店舗CD] = VIEW_BASE.[店舗CD]"
        xSql = xSql & " AND 使用食材.[開始日] <= ? "
        xSql = xSql & " AND 使用食材.[終了日] > ? "
        Call xParameterList.AddVarchar(vstrBaseDate, 10)	'対象日
        Call xParameterList.AddVarchar(vstrBaseDate, 10)	'対象日
        Set xObjArgument = Nothing
    End If
        xSql = xSql & " INNER JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
        xSql = xSql & " ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "


    'メインのVIEW（VIEW_BASE）に対する抽出条件
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        xSql = xSql & " WHERE VIEW_BASE.[企業CD] = ?"
        xSql = xSql & " AND VIEW_BASE.[業態CD] = 0"
        xSql = xSql & " AND VIEW_BASE.[店舗CD] = 0"
        xSql = xSql & " AND VIEW_BASE.[半製品企業食材CD] = ?"
        Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
        Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)
    Else
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & " WHERE VIEW_BASE.[企業CD] = ?"
            xSql = xSql & " AND VIEW_BASE.[業態CD] = ?"
            xSql = xSql & " AND VIEW_BASE.[店舗CD] = ?"
            xSql = xSql & " AND VIEW_BASE.[メニューCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)           '業態CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)
        Else
            xSql = xSql & " WHERE VIEW_BASE.[企業CD] = ?"
            xSql = xSql & " AND VIEW_BASE.[店舗CD] = ?"
            xSql = xSql & " AND VIEW_BASE.[メニューCD] = ?"
            Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
            Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'メニューCD:varchar(20)
        End If
    End If

    '共通の抽出条件
    xSql = xSql & " AND VIEW_BASE.[開始日] <= ?"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & " AND VIEW_BASE.[終了日] > ?"
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '新仕入先開始日:varchar(10)
    xSql = xSql & " AND VIEW_BASE.[上位ロス管理区分] = 0"
    xSql = xSql & " AND VIEW_BASE.[上位配送部門設定区分] = 0"
    xSql = xSql & " AND ( "
    xSql = xSql & "          VIEW_BASE.[半製品区分] = 0 "
    xSql = xSql & "       OR VIEW_BASE.[階層番号] = 4 "
    xSql = xSql & "       OR (VIEW_BASE.[配送部門設定区分] = 1 OR VIEW_BASE.[ロス管理区分] <> 0) "
    xSql = xSql & "       OR (NOT EXISTS ( "
    xSql = xSql & "                 SELECT * "
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & "         FROM [VC_調理工程_レシピ展開_半製品_企業用] VIEW_EXISTS WITH(NOLOCK) "
        Else
            xSql = xSql & "         FROM [VC_調理工程_レシピ展開_半製品_店舗用] VIEW_EXISTS WITH(NOLOCK) "
        End If
    Else
        If aplngBaseTenpoCode = 0  Then
            xSql = xSql & "         FROM [VC_調理工程_レシピ展開_メニュー_業態用] VIEW_EXISTS WITH(NOLOCK) "
        Else
            xSql = xSql & "         FROM [VC_調理工程_レシピ展開_メニュー_店舗用] VIEW_EXISTS WITH(NOLOCK) "
        End If
    End If
    xSql = xSql & "                 WHERE "
    xSql = xSql & "                     ( "
    xSql = xSql & "                       (     VIEW_BASE.[半製品区分] = 1 AND VIEW_BASE.[階層番号] = 1 AND VIEW_EXISTS.[階層番号] = 2 "
    xSql = xSql & "                         AND VIEW_EXISTS.[上位半製品CD1] = VIEW_BASE.[企業食材CD] "
    xSql = xSql & "                       ) OR"
    xSql = xSql & "                       (     VIEW_BASE.[半製品区分] = 1 AND VIEW_BASE.[階層番号] = 2 AND VIEW_EXISTS.[階層番号] = 3 "
    xSql = xSql & "                         AND VIEW_EXISTS.[上位半製品CD2] = VIEW_BASE.[企業食材CD] AND VIEW_EXISTS.[上位半製品CD1] = VIEW_BASE.[上位半製品CD1]  "
    xSql = xSql & "                       ) OR "
    xSql = xSql & "                       (     VIEW_BASE.[半製品区分] = 1 AND VIEW_BASE.[階層番号] = 3 AND VIEW_EXISTS.[階層番号] = 4 "
    xSql = xSql & "                         AND VIEW_EXISTS.[上位半製品CD3] = VIEW_BASE.[企業食材CD] AND VIEW_EXISTS.[上位半製品CD1] = VIEW_BASE.[上位半製品CD1] AND VIEW_EXISTS.[上位半製品CD2] = VIEW_BASE.[上位半製品CD2]  "
    xSql = xSql & "                       ) "
    xSql = xSql & "                     ) "
    xSql = xSql & "                     AND VIEW_EXISTS.[企業CD] = VIEW_BASE.[企業CD] "
    xSql = xSql & "                     AND VIEW_EXISTS.[業態CD] = VIEW_BASE.[業態CD] "
    xSql = xSql & "                     AND VIEW_EXISTS.[店舗CD] = VIEW_BASE.[店舗CD] "
    xSql = xSql & "                     AND VIEW_EXISTS.[開始日] <= ? "
    xSql = xSql & "                     AND VIEW_EXISTS.[終了日] > ? "
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '開始日:varchar(10)
    Call xParameterList.AddVarchar(vstrBaseDate, 10)               '終了日:varchar(10)
    xSql = xSql & "                     AND VIEW_EXISTS.[上位ロス管理区分] = 0 "
    xSql = xSql & "                     AND VIEW_EXISTS.[上位配送部門設定区分] = 0 "
    If aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN Then
        xSql = xSql & "                 AND VIEW_EXISTS.[半製品企業食材CD] = VIEW_BASE.[半製品企業食材CD] "
    Else
        xSql = xSql & "                 AND VIEW_EXISTS.[メニューCD] = VIEW_BASE.[メニューCD] "
    End If
    xSql = xSql & "          )) "
    xSql = xSql & "      ) "
    xSql = xSql & " ) AS 金額計算前"
    xSql = xSql & ") AS 集計前"
    xSql = xSql & " GROUP BY"
    xSql = xSql & " 企業食材CD"
    xSql = xSql & ",企業食材名称"
    xSql = xSql & ",仕入先名称"
    xSql = xSql & ",食材調理単位"
    xSql = xSql & ",食材単価"
    xSql = xSql & ",食材廃棄率"
    xSql = xSql & ",食材歩留率"
    xSql = xSql & ",規格"
    xSql = xSql & ",自社管理項目"
    xSql = xSql & ",食材備考"
    
    xSql = xSql & " UNION ALL "

    'その他食材（直接入力）の抽出
    xSql = xSql & "SELECT"
    xSql = xSql & "    企業食材CD "
    xSql = xSql & "  , 企業食材名称 "
    xSql = xSql & "  , 仕入先名称 "
    xSql = xSql & "  , 食材使用量 * ? AS 食材使用量"
    Call xParameterList.AddNumeric(apcurMasterAmount, 9, 3)               'レシピ登録量:numeric(9, 3)
    xSql = xSql & "  , 食材調理単位 "
    xSql = xSql & "  , 食材単価 "
    xSql = xSql & "  , 食材金額 * ? AS 食材金額 "
    Call xParameterList.AddNumeric(apcurMasterAmount, 9, 3)               'レシピ登録量:numeric(9, 3)
    xSql = xSql & "  , 食材廃棄率 "
    xSql = xSql & "  , 食材歩留率 "
    xSql = xSql & "  , 規格 "
    xSql = xSql & "  , 自社管理項目 "
    xSql = xSql & "  , 食材備考 "
    xSql = xSql & "  , 1 AS ソート用"
    xSql = xSql & " FROM [VC_調理工程_レシピ食材_直接入力分] WITH(NOLOCK) "
    If aplngBaseTenpoCode <> 0 And aplngBaseRecipeKubun = 1 Then
        '店舗でレシピ区分＝１（業態／店舗）の場合、M_店舗から業態CDを求め、そこから紐づく店舗CDのレコードを取得
        xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK) "
        xSql = xSql & "   ON VC_調理工程_レシピ食材_直接入力分.企業CD = M_店舗.企業CD "
        xSql = xSql & "  AND VC_調理工程_レシピ食材_直接入力分.業態CD = M_店舗.業態CD "
    End If
    xSql = xSql & " WHERE "
    xSql = xSql & "     [VC_調理工程_レシピ食材_直接入力分].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngBaseKigyoCode, 8, 0)            '企業CD:Numeric(8, 0)
    If aplngBaseTenpoCode <> 0 And aplngBaseRecipeKubun = 1 Then
        '「店舗でレシピ区分＝１（業態／店舗）」の場合、M_店舗から業態CDを求め、そこから紐づく店舗CDのレコードを取得
        xSql = xSql & " AND [M_店舗].[店舗CD] = ? "
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[ﾚｼﾋﾟ区分] = ? "
        Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngBaseRecipeKubun, 1, 0)          'レシピ区分:Numeric(1, 0)
    Else
        '「店舗でレシピ区分＝１」以外の場合は、そのまま取得
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[業態CD] = ? "
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[店舗CD] = ? "
        xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[ﾚｼﾋﾟ区分] = ? "
        Call xParameterList.AddNumeric(aplngBaseGyotaiCode, 4, 0)           '業態CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngBaseTenpoCode, 4, 0)            '店舗CD:Numeric(4, 0)
        Call xParameterList.AddNumeric(aplngBaseRecipeKubun, 1, 0)          'レシピ区分:Numeric(1, 0)
    End If
    xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[ﾒﾆｭｰ区分] = ? "
    xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[ﾒﾆｭｰCD] = ? "
    xSql = xSql & " AND [VC_調理工程_レシピ食材_直接入力分].[新旧区分] = ? "
    Call xParameterList.AddNumeric(aplngBaseMenuKubun, 1, 0)            'ﾒﾆｭｰ区分:Numeric(1, 0)
    Call xParameterList.AddVarchar(apstrBaseMenuCode, 20)               'ﾒﾆｭｰCD:varchar(20)
    Call xParameterList.AddNumeric(aplngBaseNewOldKubun, 1, 0)          '新旧区分:Numeric(1, 0)

    xSql = xSql & " ORDER BY"
    xSql = xSql & " ソート用"
    xSql = xSql & ",企業食材CD"
    xSql = xSql & ",企業食材名称"

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetRecipeListForRecipeInfo(default_vbsfunction.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '処理続行
    Case SQL_DATA_NONE
        Call csOutputLogDebug("afGetRecipeListForRecipeInfo(default_vbsfunction.asp)", "レシピVIEW【NOTFOUND】", agblnDebugMode)
        'レシピ情報初期値保持の配列を初期化して正常終了
        Redim apDicInitialValuesRecipe(-1)
        afGetRecipeListForRecipeInfo = True
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select

    '取得結果をDictionaryに保存
    Redim apDicInitialValuesRecipe(xDBResult.RecordCnt - 1)
    For xIdx = 0 To xDBResult.RecordCnt - 1
        Set apDicInitialValuesRecipe(xIdx) = CreateObject("Scripting.Dictionary")
        apDicInitialValuesRecipe(xIdx).Add "企業食材CD",   xDBResult.RecordTbl(0, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "企業食材名称", xDBResult.RecordTbl(1, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "仕入先名称",   xDBResult.RecordTbl(2, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "食材使用量",   cfIIf(xDBResult.RecordTbl(3, xIdx) = "0", "", xDBResult.RecordTbl(3, xIdx))    '食材使用量は0の場合空文字に変換
        apDicInitialValuesRecipe(xIdx).Add "食材調理単位", xDBResult.RecordTbl(4, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "食材単価",     xDBResult.RecordTbl(5, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "食材金額",     xDBResult.RecordTbl(6, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "食材廃棄率",   xDBResult.RecordTbl(7, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "食材歩留率",   xDBResult.RecordTbl(8, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "規格",         xDBResult.RecordTbl(9, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "自社管理項目", xDBResult.RecordTbl(10, xIdx)
        apDicInitialValuesRecipe(xIdx).Add "食材備考",     xDBResult.RecordTbl(11, xIdx)
    Next 

    afGetRecipeListForRecipeInfo = True

End Function

Function afFormatDatetime(ByVal vstrSourceDateTime, ByVal vlngFormatType)
'************************************************************************
'*  関数名      : afFormatDatetime
'*  機能概要    : 日付けのフォーマット処理
'*  引数        : vstrSourceDateTime：変換対象文字列
'*              : vlngFormatType    ：フォーマット書式
'*  戻り値      : 変換後文字列
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    Dim xstrReturnDateTime

    'フォーマット書式判定
    If vlngFormatType = P_CON_LAYOUT_FORMAT_NONE Then
        '指定なしの場合は、そのまま返す
        xstrReturnDateTime = vstrSourceDateTime
    ElseIf vstrSourceDateTime = "" Then
        '入力文字列無しの場合、そのまま返す
        xstrReturnDateTime = vstrSourceDateTime
    ElseIf Mid(vstrSourceDateTime, 1, 10) = "0000/00/00" Or Mid(vstrSourceDateTime, 1, 10) = "9999/99/99" Then
        '0000/00/00、9999/99/99は空文字を返す
        xstrReturnDateTime = ""
    Else
        '指定有りの場合
        If IsDate(vstrSourceDateTime) Then
            Select Case vlngFormatType
                Case P_CON_LAYOUT_FORMAT_YMD_SLASH
                    'YYYY/MM/DD
                    xstrReturnDateTime = cfFormatDateYMD(cDate(vstrSourceDateTime))
                Case P_CON_LAYOUT_FORMAT_YMD_NENGETSU
                    'YYYY年MM月DD日
                    xstrReturnDateTime = cfFormatDateNengappi(cDate(vstrSourceDateTime))
                Case P_CON_LAYOUT_FORMAT_YMDHM_SLASH
                    'YYYY/MM/DD HH:MM
                    xstrReturnDateTime = cfFormatDateTimeYMDHM(cDate(vstrSourceDateTime))
                Case P_CON_LAYOUT_FORMAT_YMDHM_NENGETSU
                    'YYYY年MM月DD日 HH:MM
                    xstrReturnDateTime = cfFormatDateTimeNengappiHM(cDate(vstrSourceDateTime))
            End Select
        Else
            '日付けでない文字列を日付変換しようとした場合、そのまま返す
            xstrReturnDateTime = vstrSourceDateTime
        End If

    End If

    afFormatDatetime = xstrReturnDateTime
End Function

Function afCalculateHasu(ByVal vstrSourceValue, ByVal vlngHasuKubun, ByVal vlngHasuKeta)
'************************************************************************
'*  関数名      : afCalculateHasu
'*  機能概要    : 端数処理
'*  引数        : vstrSourceValue：変換対象数（文字列で受け取る）
'*              : vlngHasuKubun  ：レイアウト詳細の端数処理区分
'*              : vlngHasuKeta   ：レイアウト詳細の端数処理有効桁数
'*  戻り値      : 変換後数値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xlngMethod          '共通関数cfCalculateHasuByDigitで使用可能な端数処理区分
    Dim xlngDigit           '共通関数cfCalculateHasuByDigitで使用可能な端数処理有効桁数

    Dim xcurCalculateValue
    xcurCalculateValue = vstrSourceValue

    '数値でない場合は終了
    If Not IsNumeric(CStr(vstrSourceValue)) Then
        Call csOutputLogDebug("afCalculateHasu(default_vbsfunction.asp)", "IsNumeric判定：数値でないため変換なし…" & vstrSourceValue, agblnDebugMode)
    Else
        Call csOutputLogDebug("afCalculateHasu(default_vbsfunction.asp)", "IsNumeric判定：数値…" & vstrSourceValue, agblnDebugMode)

        'レイアウト詳細の端数処理区分処理を元に共通関数に渡す端数処理区分を取得
        '※定義が一致しているので変換無し
        xlngMethod = vlngHasuKubun

        '端数処理指定がある場合、変換実施
        If xlngMethod <> G_CON_HASU_SHORI_METHOD_NONE Then

            'レイアウト詳細の端数処理有効桁数を元に共通関数に渡す端数処理有効桁数を取得
            '※定義が一致しているので変換無し
            xlngDigit = vlngHasuKeta

            '入力を数値に変換
            xcurCalculateValue = CCur(vstrSourceValue)
            xcurCalculateValue = cfCalculateHasuByDigit(xcurCalculateValue, xlngDigit, xlngMethod)
        End If
    End If

    '戻り値はString
    afCalculateHasu = CStr(xcurCalculateValue)

End Function

Function afFormatNumberComma(ByVal vstrSourceValue, ByVal vlngKubun, ByVal vlngFormatType)
'************************************************************************
'*  関数名      : afFormatNumberComma
'*  機能概要    : 数値のコンマ編集処理
'*  引数        : vstrSourceValue：変換対象数（文字列で受け取る）
'*              : vlngKubun      ：表示内容の区分
'*              : vlngFormatType ：表示内容の書式種別
'*  戻り値      : 変換後数値
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xlngDotPosition

    afFormatNumberComma = vstrSourceValue

    Call csOutputLogDebug("afFormatNumberComma(default_vbsfunction.asp)", "Value…" & vstrSourceValue, agblnDebugMode)
    Call csOutputLogDebug("afFormatNumberComma(default_vbsfunction.asp)", "Kubun…" & vlngKubun, agblnDebugMode)
    Call csOutputLogDebug("afFormatNumberComma(default_vbsfunction.asp)", "Type …" & vlngFormatType, agblnDebugMode)

    '区分が「0,7,8」でない場合は処理終了
    Select Case vlngKubun
        Case P_CON_HYOJINAIYO_KUBUN_LABEL, P_CON_HYOJINAIYO_KUBUN_DB_MENU, P_CON_HYOJINAIYO_KUBUN_DB_RECIPE
            '処理対象
        Case Else
            Exit Function
    End Select

    '書式種別が3（端数処理可能）でない場合は処理終了
    If vlngFormatType <> 3 Then
        Exit Function
    End If

    '数値でない場合は処理終了
    If Not IsNumeric(CStr(vstrSourceValue)) Then
        Exit Function
    End If

    '小数点位置を取得してから処理実施
    xlngDotPosition = Instr(vstrSourceValue, ".")
    afFormatNumberComma = cfFormatCommaNumberTrimZero(CCur(vstrSourceValue), xlngDotPosition)

End Function

Sub asGetGamenInputValues()
'************************************************************************
'*  関数名      : asGetGamenInputValues
'*  機能概要    : 画面入力内容の取得
'*  引数        : なし
'*  備考        : 以下の２変数（Dictionary）を作成する
'*                apDicInputValues    ：画面入力値を保持
'*                apDicChohyoKoumokuId：画面入力値と同一のキーを持った帳票項目IDを保持
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************

    Const X_CON_RECIPE_PREFIX   = "R06_0"               'レシピの接頭文字列
    Const X_CON_KOUTEI_PREFIX   = "R09_0"               '調理工程の接頭文字列
    Const X_CON_ALLERGEN_PREFIX = "R11_A"               'アレルゲンの接頭文字列
    Const X_CON_CALORY_PREFIX   = "R11_N"               'カロリーの接頭文字列

    Const X_CON_NAIYO_MENU_IMAGE     = "R02_010"        'メニューの画像の表示内容ID
    Const X_CON_NAIYO_KOUTEI_IMAGE   = "R09_010"        '調理工程の画像の表示内容ID
    Const X_CON_NAIYO_KOUTEI_MEMO    = "R09_020"        '調理工程の説明文の表示内容ID
    Const X_CON_NAIYO_KOUTEI_TEXT    = "R09_TXT"        '調理工程の工程順テキストボックスID名
    Const X_CON_NAIYO_KOUTEI_HIDDEN  = "R09_HID"        '調理工程の表示有無（非表示時は）保持ID名

    '全般使用変数
    Dim xIdx
    Dim xstrNaiyoId                 '表示内容ID
    Dim xstrIdName                  '画面オブジェクトのID
    Dim xstrEdaban                  '枝番値
    Dim xstrFileId                  '画像使用時の、画像のファイルID（M_アップロードファイル管理に準拠）
    Dim xstrKey                     '作成した初期値保持のDictionary内容のKEY用変数
    Dim xstrValue                   '作成した初期値保持のDictionary内容のITEM用変数

    'レシピの処理用変数
    Dim xIdxR06                     '画面表示レシピ１行単位の処理用Idx
    Dim xlngR06EdabanMax            '枝番の最大値（画面表示されているレシピ数で、ループの上限）
    Dim xbln_R06_010_Output         'R06_010（食材ID）の画面表示有無
    Dim xstrR06Value                '画面表示値の一時保持用変数
    Dim xstrR06ChohyoKoumokuId      '対象の帳票項目IDの一時保持用変数

    '調理工程の処理用変数
    Dim xlngLoopCount               '調理工程の工程数ループ上限値
    Dim xIdxKoutei                  '調理工程の工程数ループIdx
    Dim xstrIdTextbox               '調理工程順のテキストボックスID
    Dim xstrIdHidden                '調理工程自体の表示有無を保持するオブジェクトのID
    Dim xstrValueHidden             '調理工程自体の表示有無の内容（true/false）

    'アレルゲン、栄養成分の処理用変数
    Dim xIdxAllergen                'アレルゲンのループIdx
    Dim xlngAllergenMax             'アレルゲンのループ上限値
    Dim xIdxCalory                  '栄養成分のループIdx
    Dim xlngCaloryMax               '栄養成分のループ上限値
    Dim xblnInclude

    Set apDicInputValues     = CreateObject("Scripting.Dictionary")     '画面入力値の保持用Dictionary
    Set apDicChohyoKoumokuId = CreateObject("Scripting.Dictionary")     '画面入力値に対する帳票項目ID保持用のDictionary

    '画面入力データの取得
    xbln_R06_010_Output = False
    For xIdx = 0 To apDBResult_LayoutDetailJoin.RecordCnt - 1
        xstrNaiyoId = apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, xIdx)
        Select Case Mid(xstrNaiyoId, 1, 5)

            Case X_CON_RECIPE_PREFIX
                'レシピの場合
                xlngR06EdabanMax = apRequestDataMap.GetLng("hid_R06_EdabanMax", 0)
                If (xstrNaiyoId <> "R06_010" And Not xbln_R06_010_Output) Then
                    'R06_010がレイアウトにない場合も、作成
                    For xIdxR06 = 1 To xlngR06EdabanMax
                        xstrR06Value           = apRequestDataMap.GetStrNullToDefault(afNamingByNaiyoId("R06_010", xIdxR06), "")
                        xstrR06ChohyoKoumokuId = apRequestDataMap.GetStrNullToDefault(afNamingByNaiyoId("R06_010", xIdxR06) & "_CHOHYO", "")
                        apDicInputValues.add     "R06_010" & "_" & xIdxR06, xstrR06Value
                        apDicChohyoKoumokuId.add "R06_010" & "_" & xIdxR06, xstrR06ChohyoKoumokuId
                    Next
                    xbln_R06_010_Output = True
                End If
                For xIdxR06 = 1 To xlngR06EdabanMax
                    xstrR06Value           = apRequestDataMap.GetStrNullToDefault(afNamingByNaiyoId(xstrNaiyoId, xIdxR06), "")
                    xstrR06ChohyoKoumokuId = apRequestDataMap.GetStrNullToDefault(afNamingByNaiyoId(xstrNaiyoId, xIdxR06) & "_CHOHYO", "")
                    apDicInputValues.add     xstrNaiyoId & "_" & xIdxR06, xstrR06Value
                    apDicChohyoKoumokuId.add xstrNaiyoId & "_" & xIdxR06, xstrR06ChohyoKoumokuId
                Next
                If xstrNaiyoId = "R06_010" Then
                    xbln_R06_010_Output = True
                End If

            Case X_CON_KOUTEI_PREFIX
                '調理工程の場合
                '＊＊ループ回数（描画されている工程Index上限）の取得
                xlngLoopCount = apRequestDataMap.GetLng("hidKouteiIndex", 0)
                For xIdxKoutei = 0 to xlngLoopCount - 1
                    xstrIdTextbox = afNamingByNaiyoId(X_CON_NAIYO_KOUTEI_TEXT, xIdxKoutei)
                    xstrEdaban    = apRequestDataMap.GetStrNullToDefault(xstrIdTextbox, "99999")
                    xstrIdHidden    = afNamingByNaiyoId(X_CON_NAIYO_KOUTEI_HIDDEN, xIdxKoutei)
                    xstrValueHidden = apRequestDataMap.GetStrNullToDefault(xstrIdHidden, "true")
                    If xstrEdaban = "99999" Or xstrValueHidden = "true" Then
                        '定義なし枝番、または隠し項目（消した項目）のためスキップ
                    Else
                        If xstrNaiyoId = X_CON_NAIYO_KOUTEI_IMAGE Then
                            '画像は一旦設定するが、登録したファイルでの上書はトランザクション内でDB処理とともに設定する
                            xstrIdName  = afNamingByNaiyoId(xstrNaiyoId, xIdxKoutei)
                            xstrFileId = apRequestDataMap.GetStrNullToDefault(xstrIdName & "_FileId", "")
                            apDicInputValues.add     xstrNaiyoId & "_" & xstrEdaban, xstrFileId
                            apDicChohyoKoumokuId.add xstrNaiyoId & "_" & xstrEdaban, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx)
                        Else
                            '工程詳細
                            apDicInputValues.add     xstrNaiyoId & "_" & xstrEdaban, apRequestDataMap.GetStrNullToDefault(afNamingByNaiyoId(X_CON_NAIYO_KOUTEI_MEMO, xIdxKoutei), "")
                            apDicChohyoKoumokuId.add xstrNaiyoId & "_" & xstrEdaban, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx)
                        End If
                    End If
                Next

            Case X_CON_ALLERGEN_PREFIX
                'アレルゲンの場合
                xlngAllergenMax = P_CON_ALLERGEN_COUNT_MAX  'アレルゲン 項目数
                xstrIdName  = afNamingByNaiyoId(xstrNaiyoId, 0)
                apDicInputValues.add     xstrNaiyoId, apRequestDataMap.GetStrNullToDefault(xstrIdName, "")
                apDicChohyoKoumokuId.add xstrNaiyoId, X_CON_ALLERGEN_PREFIX & "00"
                For xIdxAllergen = 1 To xlngAllergenMax
                    If xstrNaiyoId = P_CON_NAIYO_ALLERGEN_REQUIRED Then
                        '特定原材料（表示義務品目）のみ
                        Select Case xIdxAllergen
                        Case 1, 2, 15, 3, 4, 5, 6, 7
                            'えび、かに、くるみ、小麦、そば、卵、乳、落花生
                            xblnInclude = True
                        Case Else
                            xblnInclude = False
                        End Select
                    Else
                        '特定原材料に準ずるもの（推奨品目）も含める
                        xblnInclude = True
                    End If
                    If xblnInclude Then
                        xstrIdName  = afNamingByNaiyoId(xstrNaiyoId, xIdxAllergen)
                        apDicInputValues.add     X_CON_ALLERGEN_PREFIX & Right("00" & CStr(xIdxAllergen), 2), apRequestDataMap.GetStrNullToDefault(xstrIdName, "")
                        apDicChohyoKoumokuId.add X_CON_ALLERGEN_PREFIX & Right("00" & CStr(xIdxAllergen), 2), X_CON_ALLERGEN_PREFIX & Right("00" & CStr(xIdxAllergen), 2)
                    End If
                Next

            Case X_CON_CALORY_PREFIX
                '栄養成分の場合
                xlngCaloryMax = P_CON_CALORY_COUNT_MAX  '栄養成分 項目数
                xstrIdName  = afNamingByNaiyoId(xstrNaiyoId, 0)
                apDicInputValues.add     xstrNaiyoId, apRequestDataMap.GetStrNullToDefault(xstrIdName, "")
                apDicChohyoKoumokuId.add xstrNaiyoId, X_CON_CALORY_PREFIX & "00"
                For xIdxCalory = 1 To xlngCaloryMax
                    xstrIdName  = afNamingByNaiyoId(xstrNaiyoId, xIdxCalory)
                    apDicInputValues.add     X_CON_CALORY_PREFIX & Right("00" & CStr(xIdxCalory), 2), apRequestDataMap.GetStrNullToDefault(xstrIdName, "")
                    apDicChohyoKoumokuId.add X_CON_CALORY_PREFIX & Right("00" & CStr(xIdxCalory), 2), X_CON_CALORY_PREFIX & Right("00" & CStr(xIdxCalory), 2)
                Next

            Case Else
                'その他一般
                xstrIdName  = afNamingByNaiyoId(xstrNaiyoId, 0)
                If xstrIdName = afNamingByNaiyoId(X_CON_NAIYO_MENU_IMAGE, 0) Then 
                    '画像の場合は特殊処理
                    '画像は一旦設定するが、登録したファイルでの上書はトランザクション内でDB処理とともに設定する
                    xstrFileId = apRequestDataMap.GetStrNullToDefault(xstrIdName & "_FileId", "")
                    apDicInputValues.add     xstrNaiyoId, xstrFileId
                    apDicChohyoKoumokuId.add xstrNaiyoId, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx)
                Else
                    '画面入力・表示値以外を設定するデータの判定
                    If (CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, xIdx)) = P_CON_HYOJINAIYO_KUBUN_SYSTEM And CStr(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_INPUT_SOURCE, xIdx)) = "調理工程表.更新日付") Then
                        '区分「6（プログラム設定値）」、入力元「調理工程表.更新日付」の場合
                        If apstrBaseKouteihyoId = "0" Then
                            '調理工程表IDが無い場合は、まだ「保存」が行われていないので現時刻を設定しない
                            apDicInputValues.add xstrNaiyoId, ""
                        Else
                            If apstrSourceCommandName = "imgCmdPreview" Then
                                'プレビューは「保存」ではないので、最終更新日は更新せず、画面表示値を使用する
                                apDicInputValues.add xstrNaiyoId, xstrValue
                            Else
                                'プレビューでない場合は、現時刻を設定（保存時の時間を取る。画面表示時ではない。）
                                apDicInputValues.add xstrNaiyoId, apstrUpdateDate
                            End If
                        End If
                    ElseIf (CLng(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_KUBUN, xIdx)) = P_CON_HYOJINAIYO_KUBUN_SYSTEM And CStr(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_NAY_INPUT_SOURCE, xIdx)) = "調理工程表.作成日時") Then
                        '区分「6（プログラム設定値）」、入力元「調理工程表.作成日付」の場合、現時刻を設定
                        xstrValue = apRequestDataMap.GetStrNullToDefault(xstrIdName, "")
                        If xstrValue = "" Then
                            'まだ値がない場合
                            If apstrSourceCommandName = "imgCmdPreview" Then
                                'プレビューの場合はまだ「作成」がされていないので、空文字のまま設定
                                apDicInputValues.add xstrNaiyoId, xstrValue
                            Else
                                'プレビューでない場合は現時刻を設定
                                apDicInputValues.add xstrNaiyoId, apstrUpdateDate
                            End If

                        Else
                            '値がある場合は、そのまま設定
                            apDicInputValues.add xstrNaiyoId, xstrValue
                        End If
                    Else
                        '上記以外は画面値を設定
                        apDicInputValues.add xstrNaiyoId, apRequestDataMap.GetStrNullToDefault(xstrIdName, "")    
                    End If
                    apDicChohyoKoumokuId.add xstrNaiyoId, apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID, xIdx)
                End If
        End Select
    Next

    'Value値に設定された改行コードを「CrLf」に統一
    'MEMO：一旦「Cr」に統一後に「CrLf」に変換。直接「CrLf」に変換しようとすると、もともと「CrLf」があると「CrCrLfLf」みたいになる
    For Each xstrKey In apDicInputValues.Keys
        apDicInputValues.Item(xstrKey) = Replace(apDicInputValues.Item(xstrKey), vbCrLf, vbCr)
        apDicInputValues.Item(xstrKey) = Replace(apDicInputValues.Item(xstrKey), vbLf, vbCr)
        apDicInputValues.Item(xstrKey) = Replace(apDicInputValues.Item(xstrKey), vbCr, vbCrLf)
    Next

End Sub

Function afNamingByIndex(ByVal vIdx, ByVal vlngEdaban)
'************************************************************************
'*  関数名      : afNamingId
'*  機能概要    : IDの命名
'*  引数        : vIdx      ：表示対象帳票項目の、レイアウト詳細に対するIdx値
'*              : vlngEdaban：枝番（基本0、調理工程のときだけ1～）
'*  戻り値      : 命名文字列
'*  備考        : 戻り値具体例…　"id_" + "[vIdxから求めた表示内容ID]" + "_" + "[枝番]"
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    afNamingByIndex = afNamingByNaiyoId(apDBResult_LayoutDetailJoin.RecordTbl(P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID, vIdx), vlngEdaban)
End Function

Function afNamingByNaiyoId(ByVal vstrNaiyoId, ByVal vlngEdaban)
'************************************************************************
'*  関数名      : afNamingByNaiyoId
'*  機能概要    : IDの命名
'*  引数        : vstrNaiyoId：表示対象帳票項目の表示内容ID
'*              : vlngEdaban ：枝番（基本0、調理工程のときだけ1～）
'*  戻り値      : 命名文字列
'*  備考        : 戻り値具体例…　"id_" + "[表示内容ID]" + "_" + "[枝番]"
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    afNamingByNaiyoId = "id_" & vstrNaiyoId & "_" & CStr(vlngEdaban)
End Function



Sub asSetCreateStatus()
'************************************************************************
'*  関数名      : asSetCreateStatus()
'*  機能概要    : 作成ステータスの設定
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    aplngCreateStatus = P_CON_CREATESTATUS_NON
    If apstrBaseKouteihyoId <> "0" Then
        If IsEmpty(apDBResult_Temporary_ChouriKouteihyo) Then
            '一時保存データが無い場合は、未作成か作成済み
            If apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_CREATE_DATETIME, 0) = "" Then
                aplngCreateStatus = P_CON_CREATESTATUS_NON
            Else 
                aplngCreateStatus = P_CON_CREATESTATUS_CREATED
            End If
        Else
            If apDBResult_Temporary_ChouriKouteihyo.RecordCnt = 0 Then
                '一時保存データが無い場合は、未作成か作成済み
                If apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_CREATE_DATETIME, 0) = "" Then
                    aplngCreateStatus = P_CON_CREATESTATUS_NON
                Else 
                    aplngCreateStatus = P_CON_CREATESTATUS_CREATED
                End If
            Else
                '一時保存データがある場合は、一時保存か、作成済み＋一時保存
                If apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_CREATE_DATETIME, 0) = "" Then
                    aplngCreateStatus = P_CON_CREATESTATUS_TEMPORARY
                Else
                    aplngCreateStatus = P_CON_CREATESTATUS_CREATEDANDTMP
                End If
            End If
        End If
    End If
    
End Sub

Sub asSetKoukaiStatus()
'************************************************************************
'*  関数名      : asSetKoukaiStatus()
'*  機能概要    : 公開ステータスの設定
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    aplngKoukaiStatus = P_CON_KOUKAISTATUS_NON
    
    '調理工程表が無い場合は、終了
    If apstrBaseKouteihyoId = "0" Then
        Exit Sub
    End If
    '設定
    aplngKoukaiStatus = CLng(apDBResult_Standard_ChouriKouteihyo.RecordTbl(P_CON_IDX_STD_KOUTEI_HEADER_KOUKAI_STATUS, 0))

End Sub

function afGetZeiritsuSQL(ByVal vZeiritsuKbn)
'************************************************************************
'*	ファイル名	: Sub afGetZeiritsuSQL
'*	版数		: 001
'*	機能概要	: 税率（消費税率・軽減税率）を取得するSQLを作成
'*  引数        : vZeiritsuKbn ：消費税率区分
'*  戻り値      : SQL
'*	備考		: 
'*  更新履歴    : Rev 24.8.9 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
    Dim xSql
    
    'SQL文
    xSql = "  "
    xSql = xSql & " (CASE WHEN " & vZeiritsuKbn & " = 1"
    xSql = xSql & "       THEN "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111) "
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新消費税率] "
    xSql = xSql & "             WHEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111) "
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[旧消費税率] "
    xSql = xSql & "             ELSE 0 "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & "       ELSE "
    xSql = xSql & "       (CASE WHEN [M_ｺﾝﾄﾛｰﾙ].[新消費税開始日] <= CONVERT(VARCHAR, GETDATE(), 111)"
    xSql = xSql & "             THEN [M_ｺﾝﾄﾛｰﾙ].[新軽減税率] "
    xSql = xSql & "             ELSE [M_ｺﾝﾄﾛｰﾙ].[旧軽減税率] "
    xSql = xSql & "        END "
    xSql = xSql & "       ) "
    xSql = xSql & " END "
    xSql = xSql & ") "

    afGetZeiritsuSQL = xSql

End Function

%>

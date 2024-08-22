<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<!--#INCLUDE FILE="../tcf090/makeKouteihyo_html.asp"-->
<!--#INCLUDE FILE="../tcf090/makeKouteihyo_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_refreshShokuzaiTab.asp
'*  機能概要    : レシピマスタレイヤから戻った際の食材タブ再表示ajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

    Dim xlngIdIndex
    Dim xstrIdImage
    Dim xstrRecipeBaseDate
    Dim xblnExpandResipe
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

    aplngBaseKigyoCode      = apRequestDataMap.GetLng("kigyocode", 0)
    aplngBaseGyotaiCode     = apRequestDataMap.GetLng("gyotaicode", 0)
    aplngBaseTenpoCode      = apRequestDataMap.GetLng("tenpocode", 0)
    aplngBaseMenuKubun      = apRequestDataMap.GetLng("menukubun", 0)
    apstrBaseMenuCode       = apRequestDataMap.GetStrNullToDefault("menucode", "0")
    aplngBaseNewOldKubun    = apRequestDataMap.GetLng("newoldkubun", 0)
    aplngBaseRecipeKubun    = apRequestDataMap.GetLng("recipekubun", 0)
    aplngBaseSubMenuCode    = apRequestDataMap.GetLng("submenukubun", 0)
    aplngBaseZeihyojiKubun    = apRequestDataMap.GetLng("hidZeiHyojiKbn", 0)

    apcurMasterAmount       = apRequestDataMap.GetCur("masteramount", 1)

    '工程区分の取得
    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then    
        aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_HANSEIHIN
    Else
        If aplngBaseTenpoCode <> 0 Then
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_TENPO
        Else
            aplngBaseKouteiKubun = P_CON_KOUTEI_KUBUN_GYOTAI
        End If
    End If

    apstrWorkCreateDate     = cfSetDatetime()

    Call csCollectOperationLog("調理工程表：食材タブ再表示")
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'レシピ展開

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
    If aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_ShokuzaiTab()
    Else
        Call asCreateHtml_ShokuzaiTab_Error()
    End If
    Set apRequestDataMap = Nothing



Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************

    '＊＊調理工程表の情報を取得する
    If apstrBaseKouteihyoId <> "0" Then
        '調理工程表の取得（apStandard_ChouriKouteihyo）
        If (Not afGetStandard_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
            aplngErrorCode = P_CON_RESULT_CODE_KOUTEIHYO_ERROR
            Exit Sub
        End If
    End If

    '＊＊公開ステータスの設定
    Call asSetKoukaiStatus()

    '＊＊最新公開情報の取得
    Select Case aplngKoukaiStatus
        Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
            If (Not afGetHistoryLatest_ChouriKouteihyoById(apstrBaseKouteihyoId)) Then
                aplngErrorCode = P_CON_RESULT_CODE_KOUTEIHYO_SNAP_ERROR
                Exit Sub
            End If
            If (Not afGetHistoryLatest_ChouriKouteiDetailById(CStr(apDBResult_History_ChouriKouteihyo.RecordTbl(0, 0)))) Then
                aplngErrorCode = P_CON_RESULT_CODE_KOUTEIHYO_SNAP_ERROR
                Exit Sub
            End If
    End Select

    'レイアウト詳細の取得（apLayoutDetail）
    If (Not afGetLayoutDetailJoin(aplngBaseLayoutCode)) Then
        aplngErrorCode = P_CON_RESULT_CODE_LAYOUT_ERROR
        Exit Sub
    End If

    'メニュー総合
    If (Not afGetMenuInformation()) Then
        aplngErrorCode = P_CON_RESULT_CODE_MENU_ERROR
        Exit Sub
    End If

    '基準日取得
    If (Not afGetBaseDateForRecipeInfo(xstrRecipeBaseDate)) Then
        aplngErrorCode = P_CON_RESULT_CODE_MENU_ERROR
        Exit Sub
    End If

    'レシピ区分の再取得（レシピマスタレイヤで、レシピの種類を変えて登録すると、レシピ区分が変わるケースがあるため）
    If (Not afGetRecipeSetteiTani(aplngBaseRecipeKubun)) Then
        aplngErrorCode = afSetErrorCodeByResultCode(aplngResultCode, P_CON_RESULT_CODE_RECIPE_EXPAND_GET_ERROR)
        Exit Sub
    End If    

    'レシピ展開
    If (afGetNecessityOfExpandRecipe(xblnExpandResipe)) Then
        If xblnExpandResipe Then
            'レシピ展開対象へデータ登録
            If (Not afInsertWMRecipeExpandTarget()) Then
                aplngErrorCode = P_CON_RESULT_CODE_RECIPE_EXPAND_SET_ERROR
                Exit Sub
            End If
            'レシピ展開実施
            If (Not afExpandRecipe()) Then
                'MEMO：レシピ展開DLLのCall不可の環境場合は、Exit無しとすること
                aplngErrorCode = P_CON_RESULT_CODE_RECIPE_EXPAND_RUN_ERROR
                Exit Sub
            End If
        End If
    Else
        aplngErrorCode = P_CON_RESULT_CODE_RECIPE_EXPAND_SET_ERROR
        Exit Sub
    End If

    '半製品のレシピ登録数を取得
    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then
        If (Not afGetHanseihinRecipeTourokuSu(apcurMasterAmount, apstrBaseMenuCode, aplngBaseKigyoCode, aplngBaseGyotaiCode, aplngBaseNewOldKubun, aplngBaseRecipeKubun)) Then
            aplngErrorCode = P_CON_RESULT_CODE_MENU_ERROR
            Exit Sub
        End If
    End If

    'レシピView内容取得
    If (Not afGetRecipeListForRecipeInfo(xstrRecipeBaseDate)) Then
        aplngErrorCode = P_CON_RESULT_CODE_RECIPE_EXPAND_GET_ERROR
        Exit Sub
    End IF

    aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL

End Sub

Sub asCreateHtml_ShokuzaiTab()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShokuzaiTab()
'*  機能概要    : 食材タブ固有部分のHTML作成
'*  引数        : 無し
'*  備考        : 返却値は「食材タブ内の固有HTML」そのもの
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Dim xlngShokuzaiTabWidth
    Dim xIdx
    Call asCreateShokuzaiInformationLatest()
    xlngShokuzaiTabWidth = 0
    If (UBound(apRecipiTableInfoLatestList, 1) > 0) Then
        For xIdx = 0 To UBound(apRecipiTableInfoLatestList, 2)
            xlngShokuzaiTabWidth = xlngShokuzaiTabWidth + apRecipiTableInfoLatestList(0, xIdx).Width + 13
        Next
    End If
    Select Case aplngKoukaiStatus
        Case P_CON_KOUKAISTATUS_KOUKAI, P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT
            Call asCreateShokuzaiInformationKoukai()
            Call asSetStatus_ShokuzaiKoukai(apRecipiTableInfoKoukaiList, apRecipiTableInfoLatestList)
            Call asSetStatus_ShokuzaiLatest(apRecipiTableInfoLatestList, apRecipiTableInfoKoukaiList)
            If (UBound(apRecipiTableInfoKoukaiList, 1) > 0) Then
                For xIdx = 0 To UBound(apRecipiTableInfoKoukaiList, 2)
                    xlngShokuzaiTabWidth = xlngShokuzaiTabWidth + apRecipiTableInfoKoukaiList(0, xIdx).Width + 13
                Next
            End If

    End Select

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Call asCreateHtmlTabShokuzai(xlngShokuzaiTabWidth)


End Sub

Sub asCreateHtml_ShokuzaiTab_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ShokuzaiTab_Error()
'*  機能概要    : 食材タブ固有部分のHTML作成（エラー時）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
End Sub

%>


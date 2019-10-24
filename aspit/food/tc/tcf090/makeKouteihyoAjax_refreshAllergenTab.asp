<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_ajax.asp"-->
<!--#INCLUDE FILE="../tcf090/makeKouteihyo_vbs.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : makeKouteihyoAjax_refreshAllergenTab.asp
'*  機能概要    : レシピ情報変更に伴う、アレルゲンタブ内容の再表示用データ取得処理
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'************************************************************************
    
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
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")

    '作業開始時間
    apstrOperationStartDatetime = apRequestDataMap.GetStrNullToDefault("operationstartdatetime", "")

    '調理工程表情報
    apstrBaseKouteihyoId    = apRequestDataMap.GetStrNullToDefault("kouteihyoid", "0")

    'メニュー情報
    aplngBaseKigyoCode      = apRequestDataMap.GetLng("kigyocode", 0)
    aplngBaseGyotaiCode     = apRequestDataMap.GetLng("gyotaicode", 0)
    aplngBaseTenpoCode      = apRequestDataMap.GetLng("tenpocode", 0)
    aplngBaseMenuKubun      = apRequestDataMap.GetLng("menukubun", 0)
    apstrBaseMenuCode       = apRequestDataMap.GetStrNullToDefault("menucode", "0")
    aplngBaseNewOldKubun    = apRequestDataMap.GetLng("newoldkubun", 0)
    aplngBaseRecipeKubun    = apRequestDataMap.GetLng("recipekubun", 0)
    aplngBaseSubMenuCode    = apRequestDataMap.GetLng("submenukubun", 0)    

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

    aplngResultCode = G_CON_RESULT_CODE_NG

    Call csCollectOperationLog("調理工程表：アレルゲンタブ再表示")
    
    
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
    
    '--------------------------------------------------------
    ' アレルゲン情報取得
    '--------------------------------------------------------
    
    '基準日の取得
    If (Not afGetBaseDateForRecipeInfo(apstrRecipeBaseDate)) Then
        aplngResultCode = P_CON_RESULT_CODE_MENU_ERROR
        Exit Sub
    End IF

    'レシピ登録数を取得
    apcurMasterAmount = 1
    If aplngBaseMenuKubun = P_CON_MENU_KUBUN_HANSEIHIN Then
        '半製品のレシピ登録数を取得
        If (Not afGetHanseihinRecipeTourokuSu(apcurMasterAmount, apstrBaseMenuCode, aplngBaseKigyoCode, aplngBaseGyotaiCode, aplngBaseNewOldKubun, aplngBaseRecipeKubun)) Then
            aplngResultCode = P_CON_RESULT_CODE_MENU_ERROR
            Exit Sub
        End If
    End If

    'アレルゲン情報の取得
    If (Not afGetFDBAllergenInformation(apstrRecipeBaseDate)) Then
        aplngResultCode = P_CON_RESULT_CODE_SAFTYFOOD_INFO_GET_ERROR
        Exit Sub
    End If

    '正常終了
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
End Sub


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
    Case G_CON_RESULT_CODE_SUCCESSFUL
        'メッセージなし
    Case P_CON_RESULT_CODE_MENU_ERROR
        xMessage = afGetMessage(aplngResultCode)
    Case P_CON_RESULT_CODE_SAFTYFOOD_INFO_GET_ERROR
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
<% 
    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        For Each xstrKey In apDicInitialValuesFDBAllergen.Keys() 
%>
        ,"<% cwStr(xstrKey) %>" : "<% cwStr(apDicInitialValuesFDBAllergen.Item(xstrKey)) %>"
<% 
        Next
    End If 
%>
}
<%
End Sub
%>

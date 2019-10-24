<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../tmf400/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_shoninRouteAllUpdate.asp
'*  機能概要    : 食材承認ルート一括更新処理のajax処理
'*  備考        : 
'*  更新履歴    : Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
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
    agstrLogName         = apRequestDataMap.GetStr("strLogName")
    aplngShiiresakiCode  = apRequestDataMap.GetLng("lngShiiresakiCode" , 0)
    aplngShoninRouteCode = apRequestDataMap.GetLng("lngShoninRouteCode" , 0)
    apstrUpdateDate      = cfSetDatetime()
    apintResultCode = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("食材承認ルート一括更新処理")    
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then
        
        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase

    End If    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************

    '事前に[M_食材承認ルート_仕入先]の存在確認を行う
    Dim xExistFlg_ShoninRouteShiiresaki
    If Not afGetExistFlg_MShokuzaiShoninRoute_Shiiresaki_ByKey(aplngLogonKigyoCd , aplngShiiresakiCode , 0 , xExistFlg_ShoninRouteShiiresaki) Then
        Exit Sub
    End If
    
    '処理前マスタ整合性チェックを実施する (上記確認で、[M_食材承認ルート_仕入先]が存在する場合のみ)
    If xExistFlg_ShoninRouteShiiresaki Then
        Dim xExistFlg_ShoninRoute
        If Not afGetExistFlg_MShokuzaiShoninRoute_Shiiresaki_ByKey(aplngLogonKigyoCd , aplngShiiresakiCode , aplngShoninRouteCode , xExistFlg_ShoninRoute) Then
            Exit Sub
        End If
        '上記データが存在しなければ、対象ﾙｰﾄCD関連付け無しエラーとして処理を中断する。
        If Not xExistFlg_ShoninRoute Then
            apintResultCode = P_CON_RESULT_CODE_LINKAGE_DATA_NONE_ROUTE_CODE
            Exit Sub
        End If
    End If

    '承認ルート更新対象のM_業者企業食材のキー情報リストを取得する
    Dim xShokuzaiKeyData
    If Not afSelectShokuzaiKeyDataForRouteUpdate(aplngLogonKigyoCd , aplngShiiresakiCode , aplngShoninRouteCode , xShokuzaiKeyData) Then
        Exit Sub
    End If
    
   '取得したキー情報リストをもとに1件ずつM_業者企業食材の食材承認ルート更新を行っていく
    Dim xShokuzaiId
    For Each xShokuzaiId In xShokuzaiKeyData.RecordTbl    
        If Not afUpdateMGyoshaKigyoShokuzaiSetRoute(xShokuzaiId , aplngShoninRouteCode) Then
            Exit Sub
        End If    
    Next
        
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

End Sub


Function afGetExistFlg_MShokuzaiShoninRoute_Shiiresaki_ByKey(ByVal vKigyoCode , ByVal vShiiresakiCode , ByVal vRouteCode, ByRef vExistFlgResult)
'************************************************************************
'*  関数名      : Function afGetExistFlg_MShokuzaiShoninRoute_Shiiresaki_ByKey()
'*  機能概要    : [M_食材承認ルート_仕入先]を引数で渡されたキーにて存在確認を行い、結果をフラグにセットしを返却する
'*  引数        : vKigyoCode      : 企業CD
'*              : vShiiresakiCode : 仕入先CD
'*              : vRouteCode      : 食材承認ルートCD (※0が渡ってきた場合は指定無しとみなす)
'*              : vExistFlgResult : 存在フラグ (ByRef)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetExistFlg_MShokuzaiShoninRoute_Shiiresaki_ByKey = False

    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " SELECT * "
    xSql = xSql & " FROM [M_食材承認ルート_仕入先] WITH(NOLOCK) "
    xSql = xSql & " WHERE 企業CD           = ? "
    xSql = xSql & "   AND 仕入先CD         = ? "
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)      '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(vShiiresakiCode, 8, 0) '仕入先CD, numeric(8, 0)

    '食材承認ルートCDが0以外の場合のみ以下絞り込み
    If vRouteCode <> 0 Then    
        xSql = xSql & "   AND 食材承認ルートCD = ? "
        Call xParameterList.AddNumeric(vRouteCode, 4, 0)      '食材承認ルートCD, numeric(4, 0)
    End If

    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetExistFlg_MShokuzaiShoninRoute_Shiiresaki_ByKey(kensakuAjax_shoninRouteAllUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        vExistFlgResult = True
    Case SQL_DATA_NONE
        vExistFlgResult = False
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetExistFlg_MShokuzaiShoninRoute_Shiiresaki_ByKey = True

End Function


Function afSelectShokuzaiKeyDataForRouteUpdate(ByVal vKigyoCode , ByVal vShiiresakiCode , ByVal vRouteCode , ByRef vDBResult)
'************************************************************************
'*  関数名      : Function afSelectMGyoshaKigyoShokuzaiForRouteAllUpdate()
'*  機能概要    : 承認ルート更新対象のM_業者企業食材のキー情報を取得する
'*  引数        : vKigyoCode      : 企業CD
'*              : vShiiresakiCode : 仕入先CD
'*              : vRouteCode      : 食材承認ルートCD
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList

    afSelectShokuzaiKeyDataForRouteUpdate = False

    Set xParameterList = New ParameterList
    
    '[M_業者企業食材]の主キー([食材ID])を取得
    xSql = ""
    xSql = xSql & " SELECT [M_業者企業食材].[食材ID] "
    xSql = xSql & " FROM [M_業者企業食材] WITH (NOLOCK)"
    '食材ごとの最新ステータスが2(:承認済)または3(:確認済)のデータのみ対象とする
    xSql = xSql & "  INNER JOIN M_業者企業食材_承認履歴"
    xSql = xSql & "  ON M_業者企業食材.食材ID = M_業者企業食材_承認履歴.食材ID"
    xSql = xSql & "  AND NOT EXISTS ("
    xSql = xSql & "     SELECT * FROM M_業者企業食材_承認履歴 MIRROR"
    xSql = xSql & "	    WHERE MIRROR.食材ID = M_業者企業食材_承認履歴.食材ID"
    xSql = xSql & "	      AND MIRROR.更新日時 > M_業者企業食材_承認履歴.更新日時"
    xSql = xSql & "  )"
    xSql = xSql & "  AND M_業者企業食材_承認履歴.ステータス IN (2,3)"
    xSql = xSql & " WHERE [M_業者企業食材].企業CD = ? "
    xSql = xSql & "   AND [M_業者企業食材].業者CD = ? "
    xSql = xSql & "   AND [M_業者企業食材].食材承認ルートCD <> ? "

    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)      '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(vShiiresakiCode, 8, 0) '仕入先CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vRouteCode, 4, 0)      '食材承認ルートCD, numeric(4, 0)

    Set vDBResult = cfSelectArrayData(xSql, xParameterList, "afSelectShokuzaiKeyDataForRouteUpdate(kensakuAjax_shoninRouteAllUpdate.asp)")
    Select Case vDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If vDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afSelectShokuzaiKeyDataForRouteUpdate = True

End Function

Function afUpdateMGyoshaKigyoShokuzaiSetRoute(ByVal vShokuzaiId , ByVal vRouteCode)
'************************************************************************
'*  関数名      : Function afUpdateMGyoshaKigyoShokuzaiSetRoute()
'*  機能概要    : M_業者企業食材のデータについて食材承認ルートコードの更新を行う
'*  引数        : vShokuzaiId              : (Key)食材ID
'*              : vRouteCode               : 更新する食材承認ルートCD
'*  戻り値      : True:正常時、False:異常時
'*  備考        : [M_業者企業食材]は付随するトリガ[TR_業者企業食材更新]の処理の都合上、1件ずつUPDATEしていかなくてはならない。
'*  更新履歴    : Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
Const X_LAST_UPDATE_STATUS_CODE_DISPLAY = 10   '[M_業者企業食材].[最終更新ｽﾃｰﾀｽ]の区分値[画面より更新]
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afUpdateMGyoshaKigyoShokuzaiSetRoute = False
    
    Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & " UPDATE [M_業者企業食材] SET "
    xSql = xSql & "    [食材承認ルートCD]     = ? "
    Call xParameterList.AddNumeric(vRouteCode, 4, 0)      '食材承認ルートCD, numeric(4, 0)
    xSql = xSql & "  , [最終更新ユーザID]     = ? "    
    Call xParameterList.AddVarchar(apstrLogonUserId , 8)  'ﾕｰｻﾞID          , varchar(8)
    xSql = xSql & "  , [最終更新利用者区分]     = ? "    
    Call xParameterList.AddNumeric(apstrComType, 1, 0)     '最終更新利用者区分 , numeric(1, 0)
    xSql = xSql & "  , [最終更新ｽﾃｰﾀｽ] = ? "
    Call xParameterList.AddNumeric(X_LAST_UPDATE_STATUS_CODE_DISPLAY, 2, 0) '最終更新ｽﾃｰﾀｽ, numeric(2, 0)
    xSql = xSql & "  , [最終更新日付]         = ? "
    Call xParameterList.AddVarchar(apstrUpdateDate , 19)  '最終更新日時    , varchar(19)
    xSql = xSql & " WHERE [食材ID]         = ? "
    Call xParameterList.AddNumeric(vShokuzaiId, 12, 0)      '食材ID  , numeric(12, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateMGyoshaKigyoShokuzaiSetRoute(kensakuAjax_shoninRouteAllUpdate.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afUpdateMGyoshaKigyoShokuzaiSetRoute = True

End Function


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write afGetMessage(apintResultCode) %>"
}
<%
End Sub
%>

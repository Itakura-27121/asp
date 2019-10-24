<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->   <%'マルチデバイス対応'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_meisai.asp
'*  機能概要    : 検索実行時のajax処理
'*  備考        : 
'*  更新履歴    : 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
    Dim apRequestDataMap
    Dim aplngResultCode
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfSessionCheck_t() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agblnDebugMode       = (apRequestDataMap.GetStr("blnDebugMode") = "True")
    aplngResultCode      = G_CON_RESULT_CODE_NG
    
    Call csCollectOperationLog("検索実行")
    
    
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
    Call asCreateJSON_MeisaiSearch()
    Set apRequestDataMap = Nothing

    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
    
    '検索結果存在チェック
    if afDataExistCheck() = False Then
        Exit Sub
    End If

    
End Sub



Function afDataExistCheck()
'************************************************************************
'*  関数名　　: Sub afDataExistCheck() 
'*  版数　　　: 001
'*  機能概要　: データ存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
afDataExistCheck = False

    Dim xstrhidPhase            '起動元（企業・仕入先・メーカー）
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xstrFirstCode_From
    Dim xstrFirstCode_To
    Dim xstrFirstCode_Joken   
    Dim xstrFirstName    
    Dim xstrSecondCode_From
    Dim xstrSecondCode_To
    Dim xstrSecondCode_Joken   
    Dim xstrSecondName    
    Dim xstrTenpoKbn

    xstrhidPhase                = apRequestDataMap.GetStr("strhidPhase")
    xstrFirstCode_From          = apRequestDataMap.GetStr("strFirstCode_From")
    xstrFirstCode_To            = apRequestDataMap.GetStr("strFirstCode_To")
    xstrFirstCode_Joken         = apRequestDataMap.GetLng("strFirstCode_Joken",9)
    xstrFirstName               = apRequestDataMap.GetStr("strFirstName")
    xstrSecondCode_From         = apRequestDataMap.GetStr("strSecondCode_From")
    xstrSecondCode_To           = apRequestDataMap.GetStr("strSecondCode_To")
    xstrSecondCode_Joken        = apRequestDataMap.GetLng("strSecondCode_Joken",9)
    xstrSecondName              = apRequestDataMap.GetStr("strSecondName")
    xstrTenpoKbn                = apRequestDataMap.GetLng("strTenpoKbn",9)
      
    'DB接続
    If Not(cfConnectDatabase) Then
        call asDisplayMsg(99)        
        Response.End()
    End If

    Select Case xstrhidPhase
    Case CON_HONBU
		Set xParameterList = New ParameterList
		xSql = "SELECT TOP 1"
		    xSql = xSql & " [M_企業].[企業CD]"
		    xSql = xSql & ",[M_企業].[企業略称]"
		    xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
            xSql = xSql & " LEFT JOIN [M_店舗] WITH(NOLOCK)"
            xSql = xSql & "  ON  [M_企業].[企業CD] = [M_店舗].[企業CD]"
            xSql = xSql & " WHERE 1 = 1"
		    Select Case xstrFirstCode_Joken
	        Case G_CON_SHITEI_METHOD_VALUE
	            if xstrFirstCode_From <> "" then
                    xSql = xSql & " AND [M_企業].[企業CD] = ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_From, 8, 0)
                End if
	        Case G_CON_SHITEI_METHOD_RANGE
	            If (xstrFirstCode_From <> "") Then
                    xSql = xSql & " AND [M_企業].[企業CD] >= ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_From, 8, 0)
	            End If
	            If (xstrFirstCode_To <> "") Then
                    xSql = xSql & " AND [M_企業].[企業CD] <= ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_To, 8, 0)
	            End If
	        End Select
	        if xstrFirstName <> "" then
                xSql = xSql & " AND (   [M_企業].[企業略称] LIKE ?"
                xSql = xSql & "      OR [M_企業].[企業名称] LIKE ?"
                xSql = xSql & "      OR [M_企業].[企業ｶﾅ名称] LIKE ? )"
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
	        End If

    		Select Case xstrSecondCode_Joken
	        Case G_CON_SHITEI_METHOD_VALUE
	            If xstrSecondCode_From <> "" then
                    xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_From, 4, 0)
                End If
	        Case G_CON_SHITEI_METHOD_RANGE
	            If (xstrSecondCode_From <> "") Then
                    xSql = xSql & " AND [M_店舗].[店舗CD] >= ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_From, 4, 0)
	            End If
	            If (xstrSecondCode_To <> "") Then
                    xSql = xSql & " AND [M_店舗].[店舗CD] <= ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_To, 4, 0)
	            End If
	        End Select
	        if xstrSecondName <> "" then
                xSql = xSql & " AND (   [M_店舗].[店舗名称] LIKE ?"
                xSql = xSql & "      OR [M_店舗].[店舗ｶﾅ名称] LIKE ? )"
                Call xParameterList.AddVarchar("%" & xstrSecondName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrSecondName & "%", 52)
	        End If
            If xstrTenpoKbn <> 9 Then
                xSql = xSql & " AND [M_店舗].[店舗区分] = ?"
                Call xParameterList.AddNumeric(xstrTenpoKbn, 1, 0)
            End If
		
    Case CON_SIIRE
		Set xParameterList = New ParameterList
		    xSql = "SELECT TOP 1"
		    xSql = xSql & " [M_仕入先].[仕入先CD]"
		    xSql = xSql & ",[M_仕入先].[仕入先略称]"
		    xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
            xSql = xSql & " LEFT JOIN [M_仕入先営業所] WITH(NOLOCK)"
            xSql = xSql & "  ON  [M_仕入先].[仕入先CD] = [M_仕入先営業所].[仕入先CD]"
            xSql = xSql & " WHERE 1 = 1"
		    Select Case CLng(xstrFirstCode_Joken)
	        Case G_CON_SHITEI_METHOD_VALUE
	            if xstrFirstCode_From <> "" then
                    xSql = xSql & " AND [M_仕入先].[仕入先CD] = ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_From, 8, 0)
                End if
	        Case G_CON_SHITEI_METHOD_RANGE
	            If (xstrFirstCode_From <> "") Then
                    xSql = xSql & " AND [M_仕入先].[仕入先CD] >= ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_From, 8, 0)
	            End If
	            If (xstrFirstCode_To <> "") Then
                    xSql = xSql & " AND [M_仕入先].[仕入先CD] <= ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_To, 8, 0)
	            End If
	        End Select
	        if xstrFirstName <> "" then
                xSql = xSql & " AND (   [M_仕入先].[仕入先略称] LIKE ?"
                xSql = xSql & "      OR [M_仕入先].[仕入先名称] LIKE ?"
                xSql = xSql & "      OR [M_仕入先].[仕入先ｶﾅ名称] LIKE ? )"
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
	        End If

		    Select Case xstrSecondCode_Joken
	        Case G_CON_SHITEI_METHOD_VALUE
	            If xstrSecondCode_From <> "" then
                    xSql = xSql & " AND [M_仕入先営業所].[営業所CD] = ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_From, 3, 0)
                End If
	        Case G_CON_SHITEI_METHOD_RANGE
	            If (xstrSecondCode_From <> "") Then
                    xSql = xSql & " AND [M_仕入先営業所].[営業所CD] >= ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_From, 3, 0)
	            End If
	            If (xstrSecondCode_To <> "") Then
                    xSql = xSql & " AND [M_仕入先営業所].[営業所CD] <= ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_To, 3, 0)
	            End If
	        End Select
	        if xstrSecondName <> "" then
                xSql = xSql & " AND (   [M_仕入先営業所].[営業所名称] LIKE ?"
                xSql = xSql & "      OR [M_仕入先営業所].[営業所略称] LIKE ?"
                xSql = xSql & "      OR [M_仕入先営業所].[営業所ｶﾅ名称] LIKE ? )"
                Call xParameterList.AddVarchar("%" & xstrSecondName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrSecondName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrSecondName & "%", 52)
	        End If
    Case CON_MAKERKBN
		    Set xParameterList = New ParameterList
		    xSql = "SELECT TOP 1"
		    xSql = xSql & " [M_メーカー].[ASPITメーカーCD]"
		    xSql = xSql & ",[M_メーカー].[メーカー略称]"
		    xSql = xSql & " FROM [M_メーカー] WITH(NOLOCK)"
            xSql = xSql & " WHERE 1 = 1"
		    Select Case CLng(xstrFirstCode_Joken)
	        Case G_CON_SHITEI_METHOD_VALUE
	            if xstrFirstCode_From <> "" then
                    xSql = xSql & " AND [M_メーカー].[ASPITメーカーCD] = ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_From, 8, 0)
                End if
	        Case G_CON_SHITEI_METHOD_RANGE
	            If (xstrFirstCode_From <> "") Then
                    xSql = xSql & " AND [M_メーカー].[ASPITメーカーCD] >= ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_From, 8, 0)
	            End If
	            If (xstrFirstCode_To <> "") Then
                    xSql = xSql & " AND [M_メーカー].[ASPITメーカーCD] <= ?"
                    Call xParameterList.AddNumeric(xstrFirstCode_To, 8, 0)
	            End If
	        End Select
	        if xstrFirstName <> "" then
                xSql = xSql & " AND (   [M_メーカー].[メーカー略称] LIKE ?"
                xSql = xSql & "      OR [M_メーカー].[メーカー名称] LIKE ?"
                xSql = xSql & "      OR [M_メーカー].[メーカー略称ｶﾅ名称] LIKE ?"
                xSql = xSql & "      OR [M_メーカー].[メーカーｶﾅ名称] LIKE ? )"
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
                Call xParameterList.AddVarchar("%" & xstrFirstName & "%", 52)
	        End If
    End Select

    
    'SQL実行
    xResultCode =cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "afDataExistCheck(kensakuAjax_meisai.asp)", "aspselect", agblnDebugMode)
    SELECT CASE xResultCode
    Case SQL_SUCCESS
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    CASE SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA   
    CASE Else 
        'SQL_NG
        Set xParameterList = Nothing
        Call cfCloseDatabase
                
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If    
    End SELECT
    Set xParameterList = Nothing
    'DB接続解除
    Call cfCloseDatabase

afDataExistCheck = True

End Function


Sub asCreateJSON_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiSearch()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_DUPLICATE
        '"コード「{1}」は登録済みです。"
        xMessage = Replace(Replace(MSG_ERR042, "{0}", ""), "{1}", apRequestDataMap.GetLng("lngPrototypeCode_Insert", 0))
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
}
<%
End Sub
%>

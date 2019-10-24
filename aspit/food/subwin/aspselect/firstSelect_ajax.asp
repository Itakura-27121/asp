<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : firstSelect_ajax.asp
'*  機能概要        : 上位セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
    '■変数宣言
    '・引継パラメータ
    Dim xstrSelectId            'セレクトボックスのID
    Dim xstrhidPhase            '起動元（企業・仕入先・メーカー）
    Dim xintFlgNoSelect         '選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintValueType           '値の持ち方（0:上位CD、その他:エラー）
    Dim xblnDebugMode           'デバッグモードフラグ
    '・その他
    Dim xDataListCnt
    Dim xDataListTbl()
    Dim xSql
    Dim xParameterList
    Dim xValue
    Dim xText
    Dim xOptionId
    Dim xIdx
    Dim xstrFirstCode_From
    Dim xstrFirstCode_To
    Dim xstrFirstCode_Joken   
    Dim xstrFirstName    
    Dim xstrSecondCode_From
    Dim xstrSecondCode_To
    Dim xstrSecondCode_Joken   
    Dim xstrSecondName     
    Dim xstrTenpoKbn    
    Dim apRequestDataMap
         
    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    xstrSelectId                = apRequestDataMap.GetStr("strSelectId")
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
    xintFlgNoSelect             = apRequestDataMap.GetLng("intFlgNoSelect", 0)
	xintValueType               = apRequestDataMap.GetLng("intValueType", "0")
    xblnDebugMode               = (apRequestDataMap.GetStr("blnDebugMode") = "True")
    agintDefaultDBConnection    = apRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    
    '--------------------------------------------------------
    ' 表示上位リスト取得
    '--------------------------------------------------------
    'DB接続
    If Not(cfConnectDatabase) Then
        Call csOutputLogTxt(err.number, "cfConnectDatabase(firstSelect_ajax.asp):" & err.Description, "Error", "aspselect")
        Response.End()
    End If
    
        Select Case xstrhidPhase
        Case CON_HONBU
		    Set xParameterList = New ParameterList
		    xSql = "SELECT DISTINCT"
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
		    xSql = xSql & " ORDER BY"
		    xSql = xSql & " [M_企業].[企業CD]"
		
        Case CON_SIIRE

		    Set xParameterList = New ParameterList
		    xSql = "SELECT DISTINCT"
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
                    Call xParameterList.AddNumeric(xstrSecondCode_From, 4, 0)
                End If
	        Case G_CON_SHITEI_METHOD_RANGE
	            If (xstrSecondCode_From <> "") Then
                    xSql = xSql & " AND [M_仕入先営業所].[営業所CD] >= ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_From, 4, 0)
	            End If
	            If (xstrSecondCode_To <> "") Then
                    xSql = xSql & " AND [M_仕入先営業所].[営業所CD] <= ?"
                    Call xParameterList.AddNumeric(xstrSecondCode_To, 4, 0)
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
		    xSql = xSql & " ORDER BY"
		    xSql = xSql & " [M_仕入先].[仕入先CD]"

        Case CON_MAKERKBN
    		Set xParameterList = New ParameterList
		    xSql = "SELECT "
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
		    xSql = xSql & " ORDER BY"
		    xSql = xSql & " [M_メーカー].[ASPITメーカーCD]"
        End Select

    
    'SQL実行
    If cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(firstSelect_ajax.asp)", "aspselect", xblnDebugMode) = SQL_NG Then
        Set xParameterList = Nothing
        Call cfCloseDatabase
        Response.End()
    End If
    Set xParameterList = Nothing
    'DB接続解除
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' HTML作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    
    If xintFlgNoSelect > 0 Then
        '先頭の選択無し<option>を作成
            xValue = "NOSELECT"
            xText  = "選択なし"
            xOptionId = "idOption0_" & xstrSelectId
        %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
    End If
    'DB取得項目から<option>を作成
    If xDataListCnt > 0 Then
        For xIdx = 0 To UBound(xDataListTbl, 2)
            Select Case xintValueType
            Case "0"
                xValue = xDataListTbl(0, xIdx)
                xText  = xDataListTbl(1, xIdx)
                xOptionId = "idOption_" & xstrSelectId & "_" & xValue
            End Select
            %><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
        Next
    End If
%>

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
'*  モジュール名    : secondSelect_js.asp
'*  機能概要        : 下位のセレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xlngSelFirstCd			'選択企業CD(選択無し時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
	Dim xblnDebugMode			'デバッグモードフラグ
    Dim xstrhidPhase            '起動元（企業・仕入先・メーカー）
	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xArray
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
	xstrSelectId				= apRequestDataMap.GetStr("strSelectId")
	xlngSelFirstCd				= apRequestDataMap.GetLng("lngSelFirstCd", 0)
	xintFlgNoSelect				= apRequestDataMap.GetLng("intFlgNoSelect", 0)
    xstrhidPhase                = apRequestDataMap.GetStr("strhidPhase")
    xstrSecondCode_From         = apRequestDataMap.GetStr("strSecondCode_From")
    xstrSecondCode_To           = apRequestDataMap.GetStr("strSecondCode_To")
    xstrSecondCode_Joken        = apRequestDataMap.GetLng("strSecondCode_Joken",9)
    xstrSecondName              = apRequestDataMap.GetStr("strSecondName")
    xstrTenpoKbn                = apRequestDataMap.GetLng("strTenpoKbn",9)
	xblnDebugMode				= (apRequestDataMap.GetStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= apRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)

	
	'--------------------------------------------------------
	' 表示下位リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xlngSelFirstCd = "NOSELECT" Then
		'選択無しのみ
		xDataListCnt = 0
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(secondSelect_js.asp):" & err.Description, "Error", "aspselect")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList

        Select Case xstrhidPhase
        Case CON_HONBU
		    xSql = "SELECT"
		    xSql = xSql & " [M_店舗].[企業CD]"
		    xSql = xSql & ",STR(店舗区分,1)+REPLACE(STR(店舗CD,4),' ',0)"
		    xSql = xSql & ",RIGHT('000' + CONVERT(varchar,[M_店舗].[店舗CD]),4) + ' : ' + [M_店舗].[店舗名称]"
		    xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"

		    xSql = xSql & " WHERE [M_店舗].[企業CD]= ?"
		    Call xParameterList.AddNumeric(xlngSelFirstCd, 8, 0)	'企業CD…Numeric(8, 0)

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
		    xSql = xSql & " CASE WHEN [M_店舗].[店舗区分] = 1 THEN -1 ELSE [M_店舗].[店舗区分] END"
		    xSql = xSql & ",[M_店舗].[店舗CD]"
		
        Case CON_SIIRE

    		xSql = "SELECT"
		    xSql = xSql & " [M_仕入先営業所].[仕入先CD]"
		    xSql = xSql & ",[M_仕入先営業所].[営業所CD]"
		    xSql = xSql & ",RIGHT('000' + CONVERT(varchar,[M_仕入先営業所].[営業所CD]),3) + ' : ' + [M_仕入先営業所].[営業所名称]"
		    xSql = xSql & " FROM [M_仕入先営業所] WITH(NOLOCK)"

		    xSql = xSql & " WHERE [M_仕入先営業所].[仕入先CD]= ?"
		    Call xParameterList.AddNumeric(xlngSelFirstCd, 8, 0)	'仕入先CD…Numeric(8, 0)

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
		    xSql = xSql & " ORDER BY [M_仕入先営業所].[営業所CD]"


        Case CON_MAKERKBN

        End Select

		'SQL実行
		If cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(secondSelect_js.asp)", "aspselect", xblnDebugMode) = SQL_NG Then
			Set xParameterList = Nothing
			Call cfCloseDatabase
			Response.End()
		End If
		Set xParameterList = Nothing
		'DB接続解除
		Call cfCloseDatabase
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
    If xstrhidPhase = CON_HONBU And xDataListCnt > 0 Then
        xintFlgNoSelect = 0
    End If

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
            xValue = xDataListTbl(1, xIdx)
			xText  = xDataListTbl(2, xIdx)
			xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>

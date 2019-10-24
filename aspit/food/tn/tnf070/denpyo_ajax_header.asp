<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf070/const.asp"-->
<!--#INCLUDE FILE="../tnf070/denpyo_vbs.asp"-->
<!--#INCLUDE FILE="../tnf070/default_html.asp"-->
<%
'************************************************************************
'*  ファイル名  : denpyo_ajax_header.asp
'*  機能概要    : 伝票ヘッダ項目変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	'xTimer1 = CDbl(Timer())
	Set apRequestDataMap = New RequestDataMap
	'xTimer2 = CDbl(Timer())
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apstrDenpyoNumber			= apRequestDataMap.GetStr("strDenpyoNumber")
	apintDenpyoKubun            = apRequestDataMap.GetInt("intDenpyoKubun", P_CON_DENPYOU_KUBUN_NORMAL)
	apstrDefaultDenpyoNumber    = apRequestDataMap.GetStr("strDefaultDenpyoNumber")
	apdateHacchubi	            = apRequestDataMap.GetStr("dateHacchubi")
    apdateNouhinbi              = apRequestDataMap.GetStr("dateNouhinbi")
	aplngKigyoCd				= apRequestDataMap.GetLng("lngShiiresakiHacchuKigyo", 0)
	apintTenpoCd                = apRequestDataMap.GetLng("lngShiiresakiHacchuTenpo", 0)
    aplngShiiresakiCd           = apRequestDataMap.GetLng(("lngHacchuSakiShiiresaki"),0)
    apintEigyoshoCd             = apRequestDataMap.GetInt("intEigyoshoCd", 0)
	aplngHacchumotoShiiresakiCd = apRequestDataMap.GetLng("lngHacchuMotoShiiresaki", 0)

	apstrWorkCreateDate			= apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
	apblnMeisaiDeleteFlg        = (apRequestDataMap.GetInt("intMeisaiClearFlg", 0) = 1)
	apstrSourceId				= apRequestDataMap.GetStr("strSourceId_Header")
	'Call csOutputLogDebug("(meisai_ajax_search.asp)", err.Description & ":リクエストパラメータ処理秒数=" & (xTimer2 - xTimer1), True)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL  
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_HeaderSearch()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------

	Call asCreateHtml_HeaderSearch()

	Set apRequestDataMap = Nothing
	
Sub asMain_HeaderSearch()
'************************************************************************
'*  関数名      : Sub asMain_HeaderSearch()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	
	If apblnMeisaiDeleteFlg Then
	    '--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork_MeisaiSearch() Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Exit Sub
		End If
	End If
	
	Select Case apstrSourceId
	Case "lngShiiresakiHacchuTenpo"
	    If apintTenpoCd = 0 Then
	        apintDenpyoNumberRequireFlg = 0
	        apstrNouhinBikou = ""
	        aplngHacchumotoShiiresakiCd = 0
	        apintHacchumotoEigyoshoCd   = 0
	        apstrHacchumotoShiiresakiName = ""
	        apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	        Exit Sub
	    End If
	    '--------------------------------------------------------
		' 納品備考の初期表示値・発注元伝票番号必須フラグの取得
		'--------------------------------------------------------
		If Not afGetJishaKanri_TenpoInfomation(apintDenpyoNumberRequireFlg, apstrNouhinBikou) Then
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Exit Sub
		End If
		
		If aplngShiiresakiCd <> 0 Then
		    '--------------------------------------------------------
		    ' 営業所情報を取得
		    '--------------------------------------------------------
		    If Not afGetHacchusakiEigyosho() Then
		        Exit Sub
		    End If
		End If
		
		'--------------------------------------------------------
		' 中帳合情報を取得
		'--------------------------------------------------------
		If Not afGetHacchumotoShiiresaki() Then
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Exit Sub
		End If

	
	Case "lngHacchuSakiShiiresaki"
	    If apintTenpoCd <> 0 Then
		    '--------------------------------------------------------
		    ' 営業所情報を取得
		    '--------------------------------------------------------
		    If Not afGetHacchusakiEigyosho() Then
		        Exit Sub
		    End If
		End If

	Case Else
		
	End Select
	
	
End Sub



Function afGetHacchusakiEigyosho()
'************************************************************************
'*  関数名      : Function afGetHacchusakiEigyosho
'*  機能概要    : 発注先営業所のデータを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得した値は変数に入れる
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xHacchuDisableFlg
	
	afGetHacchusakiEigyosho = False
	
	Set xParameterList = New ParameterList
	'店舗別設定でのデータを取得
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_仕入先発注_発注先選択].[発注先営業所CD]"
	xSql = xSql & ",発注先営業所マスタ.[営業所名称]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[発注不可フラグ]"
	xSql = xSql & " FROM [M_仕入先発注_発注先選択] WITH (NOLOCK)"
	'---M_仕入先営業所【発注先営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 発注先営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  発注先営業所マスタ.[仕入先CD]       = [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " AND 発注先営業所マスタ.[営業所CD]       = [M_仕入先発注_発注先選択].[発注先営業所CD]"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注元仕入先CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	    '営業所CD:Numeric(3, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	            '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	            '店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)	        '仕入先CD:Numeric(8, 0)
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchusakiEigyosho(denpyo_ajax_header.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	Case  SQL_SUCCESS
	    xHacchuDisableFlg    = cfTryCInt(xTempTbl(2,0),0)
	    If xHacchuDisableFlg = 0 Then
	        apintEigyoshoCd      = cfTryCInt(xTempTbl(0,0),0)
		    apstrEigyoshoName    = cfTryCstr(xTempTbl(1,0))
		    afGetHacchusakiEigyosho = True
		Else
		    '発注不可フラグが設定されている場合
		    apintResultCode = P_CON_ERROR_CODE_CANNOT_EDIT
		    apintEigyoshoCd = 0
		    apstrEigyoshoName = ""
		    afGetHacchusakiEigyosho = False
		End If
		Set xParameterList = Nothing
		
		Exit Function
	Case Else
		'SQL_DATA_NONE
		xParameterList.Clear()
		'基本設定でのデータを取得
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	    '営業所CD:Numeric(3, 0)
	    Call xParameterList.AddNumeric(0, 8, 0)	                        '企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(0, 4, 0)	                        '店舗CD:Numeric(4, 0)
	    Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)	        '仕入先CD:Numeric(8, 0)
	    
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchusakiEigyosho(denpyo_ajax_header.asp)", apstrLogName, apblnConst_DebugMode)
	    Case SQL_NG
		    Set xParameterList = Nothing
		    apintResultCode = G_CON_RESULT_CODE_NG
		    Exit Function
	    Case SQL_DATA_NONE
	        Call csOutputSqlLog_Param(err.number, err.Description, "afGetHacchusakiEigyosho(denpyo_ajax_header.asp):DATA_NONE", xSql, xParameterList, "Error", apstrLogName, True)
	        Set xParameterList = Nothing
		    apintResultCode = P_CON_ERROR_CODE_CANNOT_EDIT
		    Exit Function
	    Case Else
	        apintEigyoshoCd      = cfTryCInt(xTempTbl(0,0),0)
		    apstrEigyoshoName    = cfTryCstr(xTempTbl(1,0))
	    End Select
    End Select
    
	
	Set xParameterList = Nothing
	
	afGetHacchusakiEigyosho = True

End Function

Function afGetHacchumotoShiiresaki()
'************************************************************************
'*  関数名      : Function afGetHacchumotoShiiresaki
'*  機能概要    : 中帳合情報をを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 取得した値は変数に入れる
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetHacchumotoShiiresaki = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	xSql = xSql & ",[M_仕入先発注_発注先選択].[発注元営業所CD]"
	xSql = xSql & ",CASE WHEN IsNull(中帳合自社管理情報.[宛先表示名称],'') = ''"
	xSql = xSql & " THEN 中帳合仕入先マスタ.[仕入先名称] + ' ' + 中帳合営業所マスタ.[営業所名称]"
	xSql = xSql & " ELSE 中帳合自社管理情報.[宛先表示名称] END AS 中帳合表示名称"
	xSql = xSql & " FROM [M_仕入先発注_発注先選択] WITH (NOLOCK)"
	'===JOIN===
	'---M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所【中帳合自社管理情報】
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引営業所] AS 中帳合自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合自社管理情報.[仕入先CD]     = [M_仕入先発注_発注先選択].[発注先仕入先CD]"
	xSql = xSql & " AND 中帳合自社管理情報.[取引仕入先CD] = [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合自社管理情報.[取引営業所CD] = [M_仕入先発注_発注先選択].[発注元営業所CD]"
	'---M_仕入先【中帳合仕入先マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先] AS 中帳合仕入先マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合仕入先マスタ.[仕入先CD]       = [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	'---M_仕入先営業所【中帳合営業所マスタ】
	xSql = xSql & " LEFT JOIN [M_仕入先営業所] AS 中帳合営業所マスタ WITH(NOLOCK)"
	xSql = xSql & " ON  中帳合営業所マスタ.[仕入先CD]       = [M_仕入先発注_発注先選択].[発注元仕入先CD]"
	xSql = xSql & " AND 中帳合営業所マスタ.[営業所CD]       = [M_仕入先発注_発注先選択].[発注元営業所CD]"
	'===WHERE===
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	    '営業所CD:Numeric(3, 0)
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)	            '企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apintTenpoCd, 4, 0)	            '店舗CD:Numeric(4, 0)
	
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetHacchumotoShiiresaki(denpyo_ajax_header.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case  SQL_DATA_NONE
	    aplngHacchumotoShiiresakiCd = 0
	    apintHacchumotoEigyoshoCd   = 0
	    apstrHacchumotoShiiresakiName = ""
	Case Else
		'SQL_SUCCESS
		aplngHacchumotoShiiresakiCd     = cfTryCLng(xTempTbl(0,0),0)
		apintHacchumotoEigyoshoCd       = cfTryCInt(xTempTbl(1,0),0)
		apstrHacchumotoShiiresakiName   = cfTryCStr(xTempTbl(2,0))
    End Select
    
    Set xParameterList = Nothing
    
    afGetHacchumotoShiiresaki = True
	
End Function



Sub asCreateHtml_HeaderSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_HeaderSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	
    Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidNouhinBikou" value="<% = apstrNouhinBikou %>" />
<input type="hidden" id="hidDenpyoNumberRequireFlg" value="<% = apintDenpyoNumberRequireFlg %>" />

<input type="hidden" id="hidHacchusakiEigyoshoCd" value="<% = apintEigyoshoCd %>" />
<input type="hidden" id="hidHacchusakiEigyoshoName" value="<% = apstrEigyoshoName %>" />
<input type="hidden" id="hidHacchumotoShiiresakiCd" value="<% = aplngHacchumotoShiiresakiCd %>" />
<input type="hidden" id="hidHacchumotoEigyoshoCd" value="<% = apintHacchumotoEigyoshoCd %>" />
<input type="hidden" id="hidHacchumotoShiiresakiName" value="<% = apstrHacchumotoShiiresakiName %>" />
<input type="hidden" id="hidHeaderSearchResult" value="<% = apintResultCode %>" />

<input type="hidden" id="hidSourceId_Header" value="<% = apstrSourceId %>" />
<%
End Sub



%>

<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : GyotaiSelect_ajax.asp
'*  機能概要        : 業態セレクトボックス(仕入先ログイン用)の中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 16.1.12  選択無しラベル表示区分追加対応 by 鈴木
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			    'セレクトボックスのID
	Dim xintMstReferType		    'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	    'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	    'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		    'ログオン営業所CD
	Dim xintTenpoKubun			    '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			    '基点日
	Dim xlngSelKigyoCd		    	'選択企業CD(選択無し時0)
	Dim xintFlgNoSelect		    	'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(企業)が選択無しの場合選択無しのみ))
	Dim xintNoSelectLabelType   	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintFlgHacchuBunrui		    '発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintValueType			    '値の持ち方（100:業態CD、101:企業CD8桁+業態CD4桁、その他:エラー）
	Dim xblnDebugMode			    'デバッグモードフラグ
	'・その他
    Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
    Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	Set objBASP = Nothing

	'--------------------------------------------------------
	' 表示業態リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xlngSelKigyoCd = 0 Then
		xDataListCnt = 0
	Else
        'DB接続
	    If Not(cfConnectDatabase) Then
		    Call csOutputLogTxt(err.number, "cfConnectDatabase(GyotaiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		    Response.End()
	    End If
	
	    Set xParameterList = New ParameterList
	    xSql = "SELECT"
	    xSql = xSql & " [M_業態].[企業CD]"
	    xSql = xSql & ",[M_業態].[業態CD]"
	    xSql = xSql & ",[M_業態].[業態名称]"
	    xSql = xSql & " FROM [M_業態] WITH(NOLOCK)"
	    xSql = xSql & " WHERE EXISTS "
	    xSql = xSql & "(SELECT * FROM ("
	    xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	    xSql = xSql & ") AS WK_店舗"
	    xSql = xSql & " WHERE WK_店舗.企業CD = [M_業態].[企業CD]"
	    xSql = xSql & ")"
	    If xintFlgHacchuBunrui = 1 Then
		    xSql = xSql & " AND EXISTS "
		    xSql = xSql & "(SELECT * FROM [M_業態発注分類] WITH(NOLOCK)"
		    xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = [M_業態].[企業CD]"
		    xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD]"
		    xSql = xSql & ")"
	    End If
	    xSql = xSql & " ORDER BY"
	    xSql = xSql & " [M_業態].[企業CD]"
	    xSql = xSql & ",[M_業態].[業態CD]"
	
	    'SQL実行
	    If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(GyotaiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	
	If xintFlgNoSelect > 0 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE, G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_S_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI, G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>

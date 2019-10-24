<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : GyotaiSelect_ajax.asp
'*  機能概要        : 業態セレクトボックスの中身を変更する
'*  備考            : common_t\selectbox_param\gyotai配下から利用
'*  更新履歴        : Rev 15.1.6 新規作成 by 藤本
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		'セレクトボックスのID
	Dim xintMode			'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	'ログオン企業CD
	Dim xstrLogonUserId		'ログオンユーザID
	Dim xintTenpoKubun		'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		'基点日
	Dim xlngSelKigyoCd		'選択企業CD(選択無し時0)
	Dim xstrSelGyotai		'選択業態(選択無し時0)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintFlgHacchuBunrui	'発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintValueType		'値の持ち方（0:業態CD、1:企業CD8桁+業態CD4桁、その他:エラー）
	Dim xblnDebugMode		'デバッグモードフラグ
	Dim xintCopyMotoSettingMode  '複写元の設定単位
	Dim xstrCopyMotoSelGyotai    '複写元の業態CD
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	Dim xFlg
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelGyotai				= cfRequestToCLng("lngSelGyotaiCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	xintCopyMotoSettingMode     = cfRequestToCInt("hidCopyMotoSettingMode", 0)
	xstrCopyMotoSelGyotai		= cfRequestToCStr("hidCopyMotoSelGyotai")
	
	'--------------------------------------------------------
	' 表示業態リスト取得
	'--------------------------------------------------------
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
	xSql = xSql & " FROM [M_業態]"
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & " SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",MIN(表示順) AS 表示順"
	xSql = xSql & " FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " GROUP BY "
	xSql = xSql & " 企業CD"
	xSql = xSql & ") AS WK_企業"
	xSql = xSql & " ON WK_企業.企業CD = [M_業態].[企業CD]"
	IF xintCopyMotoSettingMode = "1" AND xstrCopyMotoSelGyotai <> "" Then
		xSql = xSql & "   AND CONVERT( NUMERIC , RIGHT ( '000' + CONVERT ( VARCHAR , M_業態.業態CD ), 4 )) <> " & cint(right(xstrCopyMotoSelGyotai,4))
	End If
	If xintMode <> 0 Then
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM [M_店舗]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態].[企業CD]"
		xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
		xSql = xSql & ")"
		xFlg = False
	Else
		xFlg = True
	End If
	If xintFlgHacchuBunrui = 1 Then
		If xFlg Then
			xSql = xSql & " WHERE EXISTS "
		Else
			xSql = xSql & " AND EXISTS "
		End If
		xSql = xSql & "(SELECT * FROM [M_業態発注分類]"
		xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = [M_業態].[企業CD]"
		xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD]"
		xSql = xSql & ")"
		xFlg = False
	End If
	
	If xstrSelGyotai <> "0" Then
		If xFlg Then
			xSql = xSql & " WHERE "
		Else
			xSql = xSql & " AND "
		End If
		xSql = xSql & " [M_業態].[業態CD] <> ?"
		Call xParameterList.AddNumeric(xstrSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_企業.表示順"
	xSql = xSql & ",[M_業態].[企業CD]"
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
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintFlgNoSelect = 1 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = "選択無し"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiHaisouPatternSelect_ajax.asp
'*  機能概要        : 仕入先配送パターンセレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 14.1.20  「(ID名)_FlagNoSelect」に値2をサポート by 吉村
'*                  : Rev 14.1.20  「(ID名)_CouplingType」オプション追加対応 by 吉村
'*                  : Rev 14.1.20  「(ID名)_SpecialValueType」オプション追加対応 by 吉村
'*                  : Rev 14.2.13  「(ID名)_SpecialValueType」＝1の場合の挙動を変更 by 吉村
'*                  : Rev 18.3.7   「(ID名)_SpecialValueLabelType」オプション追加 by 鈴木
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			  'セレクトボックスのID
	Dim xintMode				  'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		  'ログオン企業CD
	Dim xstrLogonUserId			  'ログオンユーザID
	Dim xintTenpoKubun			  '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			  '基点日
	Dim xlngSelKigyoCd			  '選択企業CD(選択無し時0)
	Dim xlngShiiresakiCd		  '選択仕入先CD(選択無し時0)
	Dim xintFlgNoSelect			  '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(仕入先)が"選択無し"の場合基本配送のみ)
	Dim xintValueType			  '値の持ち方（0:配送パターンCD、1:企業CD8桁+仕入先CD8桁+配送パターンCD4桁、その他:エラー）
	Dim xintSpecialValueType	  '特殊値オプション(0:使用しない 1:最先頭項目に値=-999の"選択無し"を追加)
    Dim xintSpecialValueLabelType '特殊値オプションの選択無し項目のラベル区分
	Dim xblnDebugMode			  'デバッグモードフラグ
	'・その他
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
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xlngShiiresakiCd			= cfRequestToCLng("lngShiiresakiCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE)
	xintSpecialValueType		= cfRequestToCInt("intSpecialValueType", 0)
    xintSpecialValueLabelType	= cfRequestToCInt("intSpecialValueLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示仕入先配送パターンリスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xlngShiiresakiCd = 0 Then
		'選択無しのみ
		xDataListCnt = 0
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHaisouPatternSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		xSql = "SELECT"
		xSql = xSql & " [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
		xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD]"
		xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
		xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称]"
		xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "(SELECT"
		xSql = xSql & " 企業CD"
		xSql = xSql & ",MIN(表示順) AS 表示順"
		xSql = xSql & " FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " GROUP BY "
		xSql = xSql & " 企業CD"
		xSql = xSql & ") AS WK_企業"
		xSql = xSql & " ON WK_企業.企業CD = [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
		If xlngShiiresakiCd > 0 Then
			xSql = xSql & " WHERE [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = ?"
			Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
		End If
		xSql = xSql & " ORDER BY"
		xSql = xSql & " WK_企業.表示順"
		xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
		xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD]"
		xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
		
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShiiresakiHaisouPatternSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	
	If xintSpecialValueType = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT Then
		'最先頭の-999選択無し<option>を作成
			xValue = "-999"
			xText  = cfGetNoSelectLabelName(xintSpecialValueLabelType)
			xOptionId = "idOption_" & xstrSelectId & "_999NOSELECT"
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	If xintFlgNoSelect > 0 And Not(xintSpecialValueType = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT And xlngShiiresakiCd = 0) Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = "基本配送"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(2, xIdx)
				xText  = xDataListTbl(3, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("00000000" & xDataListTbl(1, xIdx), 8) & Right("0000" & xDataListTbl(2, xIdx), 4)
				xText  = xDataListTbl(3, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>

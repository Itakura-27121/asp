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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiHaisouPatternSelect_ajax.asp
'*  機能概要        : 仕入先配送パターン(仕入先ログイン用)セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.12.9  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 14.1.8   「(ID名)_FlagNoSelect」に値2をサポート by 吉村
'*                  : Rev 14.1.8   「(ID名)_CouplingType」オプション追加対応 by 吉村
'*                  : Rev 14.1.8   「(ID名)_SpecialValueType」オプション追加対応 by 吉村
'*                  : Rev 14.2.13  「(ID名)_SpecialValueType」＝1の場合の挙動を変更 by 吉村
'*                  : Rev 14.5.9   xblnShowValuesのフラグ誤り修正 by 吉村
'*                  : Rev 17.11.16 No.17_066 買掛締済の未検品、未出荷伝票の表示制御(s-50) by 吉村み
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			  'セレクトボックスのID
	Dim xintMstReferType		  'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	  'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	  'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		  'ログオン営業所CD
	Dim xintTenpoKubun			  '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			  '基点日
	Dim xlngSelKigyoCd			  '選択企業CD(選択無し時0)
	Dim xintFlgNoSelect			  '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
	Dim xintNoSelectLabelType	  '選択なし項目のラベル区分(現在、2:"基本配送"固定)
	Dim xintValueType			  '値の持ち方（100:配送パターンCD、101:企業CD8桁+仕入先CD8桁+配送パターンCD4桁、その他:エラー）
	Dim xintSpecialValueType	  '特殊値オプション(0:使用しない 1:最先頭項目に値=-999の"選択無し"を追加)
	Dim xintReferHacchuControl	  '発注コントロール参照区分(0:参照無し 1:連動親企業CDが[M_発注コントロール].[企業CD]に存在する場合のみ)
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
	Dim xblnShowValues
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
'	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintNoSelectLabelType		= G_CON_NOSELECT_LABEL_TYPE_KIHONHAISOU
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE)
	xintSpecialValueType		= cfRequestToCInt("intSpecialValueType", 0)
	xintReferHacchuControl		= cfRequestToCInt("intReferHacchuControl", 0)
    xintSpecialValueLabelType	= cfRequestToCInt("intSpecialValueLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xblnShowValues = True
	
	'--------------------------------------------------------
	' 表示仕入先配送パターンリスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xlngSelKigyoCd = 0 Then
		'選択無しのみ
		xDataListCnt = 0
		xblnShowValues = (xintSpecialValueType <> G_CON_SPECIAL_VALUE_TYPE_999NOSELECT)
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHaisouPatternSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		If xintReferHacchuControl = 1 Then
			' 事前チェック
			xSql = "SELECT * FROM [M_発注ｺﾝﾄﾛｰﾙ] WHERE [企業CD] = ?"
			Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
			
			Select Case cfIsExistData_Param(xSql, xParameterList, "(ShiiresakiHaisouPatternSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Response.End()
			Case SQL_DATA_NONE
				'選択無しのみ
				xDataListCnt = 0
				xblnShowValues = False
			Case Else
				'SQL_SUCCESS
				xblnShowValues = True
				xParameterList.Clear()
			End Select
		End If
		
		If xblnShowValues Then
			xSql = "SELECT"
			xSql = xSql & " [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
			xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD]"
			xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
			xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称]"
			xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
			xSql = xSql & ")"
			xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = ?"
			Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
			xSql = xSql & " ORDER BY"
			xSql = xSql & " [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD]"
			xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD]"
			xSql = xSql & ",[M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD]"
			
			'SQL実行
			If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShiiresakiHaisouPatternSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Response.End()
			End If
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
	If xintFlgNoSelect > 0 And Not(xintSpecialValueType = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT And xlngSelKigyoCd = 0) And xblnShowValues Then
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
			Case G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE, G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN
				xValue = xDataListTbl(2, xIdx)
				xText  = xDataListTbl(3, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN, G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("00000000" & xDataListTbl(1, xIdx), 8) & Right("0000" & xDataListTbl(2, xIdx), 4)
				xText  = xDataListTbl(3, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			Case G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_HAISOU_PATTERN
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(2, xIdx), 4)
				xText  = xDataListTbl(3, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>

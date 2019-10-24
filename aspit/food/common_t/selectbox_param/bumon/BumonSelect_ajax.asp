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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : BumonSelect_ajax.asp
'*  機能概要        : 部門セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.8.5   先頭行の表示「未設定」を追加 by 吉村
'*                  : Rev 13.10.17 「NoDataToNoConfig」オプションを追加 by 吉村
'*                  : Rev 13.12.20 「FlgNoSelect」オプションに値2の動作を追加 by 吉村
'*                  : Rev 14.12.8  INCLUDE対応 by 末永
'*                  : Rev 15.1.29  「NoSelectLabelType」「OneDataAutoSelected」オプションを追加 by 吉村
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 「(ID名)_ValueKigyoCd」「(ID名)_ValueTenpoCd」オプションを追加 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMode				'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xstrLogonUserId			'ログオンユーザID
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xstrSelTenpo			'選択店舗(選択無し時0)
    Dim xlngKigyoCd             '企業CD(未指定時0)
    Dim xlngTenpoCd             '店舗CD(未指定時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintEnableNoConfig		'未設定有効化フラグ(0:「未設定」を表示しない 1:「未設定」を表示する)
	Dim xintNoDataToNoConfig	'データ無し時未設定フラグ(0:設定OFF 1:データ無し時「未設定」のみを表示する)
	Dim xintOneDataAutoSelected	'単一時自動セレクトフラグ(0:設定OFF 1:データが１つの場合はそのデータのみになる)
	Dim xstrBumonKitenDate		'部門基点日(M_部門.終了日付≧部門基点日…を表示する・未指定時は共通の起点日を使用する)
	Dim xintValueType			'値の持ち方（0:部門CD、1:部門CD4桁+部門名称、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
    Dim xRequestDataMap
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
    Set xRequestDataMap = New RequestDataMap
	xstrSelectId				= xRequestDataMap.GetStr("strSelectId")
	xintMode					= xRequestDataMap.GetLng("intMode", 0)
	xlngLogonKigyoCd			= xRequestDataMap.GetLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= xRequestDataMap.GetStr("strLogonUserId")
	xintTenpoKubun				= xRequestDataMap.GetLng("intTenpoKubun", 9)
	xstrKitenDay				= xRequestDataMap.GetStr("strKitenDay")
	xlngSelKigyoCd				= xRequestDataMap.GetLng("lngSelKigyoCd", 0)
	xstrSelTenpo				= xRequestDataMap.GetStr("strSelTenpo")
    xlngKigyoCd                 = xRequestDataMap.GetLng("lngKigyoCd", 0)
    xlngTenpoCd                 = xRequestDataMap.GetLng("lngTenpoCd", 0)
	xintFlgNoSelect				= xRequestDataMap.GetLng("intFlgNoSelect", 0)
	xintNoSelectLabelType		= xRequestDataMap.GetLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintEnableNoConfig			= xRequestDataMap.GetLng("intEnableNoConfig", 0)
	xintNoDataToNoConfig		= xRequestDataMap.GetLng("intNoDataToNoConfig", 0)
	xintOneDataAutoSelected		= xRequestDataMap.GetLng("intOneDataAutoSelected", 0)
	xstrBumonKitenDate			= xRequestDataMap.GetStr("strBumonKitenDate")
	xintValueType				= xRequestDataMap.GetLng("intValueType", G_CON_BUMON_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (xRequestDataMap.GetStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= xRequestDataMap.GetLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
    Set xRequestDataMap = Nothing
	
	'--------------------------------------------------------
	' 表示部門リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xstrSelTenpo = "0" Then
		'選択無しのみ
		xDataListCnt = 0
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(BumonSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
        xSql = cfGetBumonListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xstrBumonKitenDate, _
                                         xlngSelKigyoCd, xstrSelTenpo, xlngKigyoCd, xlngTenpoCd, _
                                         xintEnableNoConfig, xintValueType, "0", "9999", "", xParameterList)
		
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(BumonSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
			Set xParameterList = Nothing
			Call cfCloseDatabase
			Response.End()
		End If
		Set xParameterList = Nothing
		'DB接続解除
		Call cfCloseDatabase
		
		If xintOneDataAutoSelected = 1 Then
			If xintEnableNoConfig = 1 Then
				If xDataListCnt = 2 Then
					xintFlgNoSelect = 0
					xDataListTbl(0, 0) = xDataListTbl(0, 1)
					xDataListTbl(1, 0) = xDataListTbl(1, 1)
					xDataListTbl(2, 0) = xDataListTbl(2, 1)
					xDataListCnt = 1
					ReDim Preserve xDataListTbl(2, 0)
				End If
			Else
				If xDataListCnt = 1 Then
					xintFlgNoSelect = 0
				End If
			End If
		End If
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
	If xintNoDataToNoConfig = 1 And xDataListCnt = 0 And xintFlgNoSelect <> 2 Then
		'先頭の未設定<option>を作成
			xValue = "-1"
			xText  = "未設定"
			xOptionId = "idOption_" & xstrSelectId & "_" & xValue
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			xValue = xDataListTbl(2, xIdx)
			xText  = xDataListTbl(1, xIdx)
			Select Case xintValueType
			Case G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_MENU_BUMON_SELECT_VALUE_TYPE_NAME
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>

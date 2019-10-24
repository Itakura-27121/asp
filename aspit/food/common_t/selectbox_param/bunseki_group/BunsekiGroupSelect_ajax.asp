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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bunseki_group/BunsekiGroupSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : BunsekiGroupSelect_ajax.asp
'*  機能概要        : 分析グループセレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴	    : Rev 16.8.18  新規作成(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		    'セレクトボックスのID
	Dim xintMode			    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	    'ログオン企業CD
	Dim xstrLogonUserId	    	'ログオンユーザID
	Dim xintTenpoKubun	    	'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay	    	'基点日
	Dim xlngSelKigyoCd	    	'選択企業CD(選択無し時0)
	Dim xintFlgNoSelect	    	'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintNoSelectLabelType	'選択無し項目のラベル区分
	Dim xintValueType		    '値の持ち方（0:分析ｸﾞﾙｰﾌﾟCD、1:企業CD8桁+分析ｸﾞﾙｰﾌﾟCD4桁、その他:エラー）
	Dim xblnDebugMode		    'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
    Dim xResultCode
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
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_BUNSEKI_GROUP_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示分析グループリスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(BunsekiGroupSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList

    xSql = cfGetBunsekiGroupListQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xintValueType , "0", "9999", "", xParameterList)
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(BunsekiGroupSelect_ajax.asp)", "selectbox_param", xblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
    End Select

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
			xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_BUNSEKI_GROUP_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_BUNSEKI_GROUP_SELECT_VALUE_TYPE_KIGYO_BUNSEKI_GROUP
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>

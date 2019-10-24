<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<%
'************************************************************************
'*  モジュール名    : HaisoPatternSelect_ajax.asp
'*  機能概要        : 配送パターンセレクトボックス(仕入先ログイン用)の中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMstReferType		'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xintValueType			'値の持ち方（100:業態配送パターンCD、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	Dim xintNoneSelectedFlag     '選択無しを含めるかどうか( 0:含めない 1:含める)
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
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xintNoneSelectedFlag        = cfRequestToCInt("intNoneSelectedFlag", 1)
	
	'--------------------------------------------------------
	' 表示配送パターンリスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(HaisoPatternSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	
	xSql = " SELECT "
	xSql = xSql & xlngSelKigyoCd & " 企業CD"
	xSql = xSql & "	,0 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "	,'基本配送' 配送ﾊﾟﾀｰﾝ名称"
	
	xSql = xSql & " UNION "
	
	xSql = xSql & " SELECT "
	xSql = xSql & "	 [M_仕入先配送パターン].[企業CD] "
	xSql = xSql & "	,[M_仕入先配送パターン].[配送ﾊﾟﾀｰﾝCD] "
	xSql = xSql & "	,[M_仕入先配送パターン].[配送ﾊﾟﾀｰﾝ名称] "
	xSql = xSql & "FROM [M_仕入先配送パターン] "
	xSql = xSql & "WHERE [M_仕入先配送パターン].[仕入先CD] = ? "
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & "AND   [M_仕入先配送パターン].[企業CD] = ? "
	Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	
	xSql = xSql & " UNION "
	xSql = xSql & " SELECT "
	xSql = xSql & xlngSelKigyoCd & " 企業CD"
	xSql = xSql & "	,99999 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "	,'全配送' 配送ﾊﾟﾀｰﾝ名称"	
	xSql = xSql & " ORDER BY 企業CD,配送ﾊﾟﾀｰﾝCD ASC"

	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HaisoPatternSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
	    
	    if xintNoneSelectedFlag = 1 then
	        ''選択無しを追加
	        %><option id="idOption_<%=xstrSelectId%>_EmptyDate" value="emptyData">選択無し</option><%
	    end if
	    
		For xIdx = 0 To UBound(xDataListTbl, 2)
			xValue = xDataListTbl(1, xIdx)
			xText  = xDataListTbl(2, xIdx)
			xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>

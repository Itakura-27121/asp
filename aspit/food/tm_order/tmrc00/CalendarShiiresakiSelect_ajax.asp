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
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
'************************************************************************
'*  モジュール名    : CalendarShiiresakiSelect_ajax.asp
'*  機能概要        : 仕入先セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.11.21  新規作成 by 内田
'*                  : Rev 16.12.22  タイムアウトによるセレクトボックス不具合暫定対応 by 末永
'*                  : Rev 17.3.7    タイムアウトによるセレクトボックス不具合完全対応 by 藤本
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
	Dim xstrSelTenpoIndex	'選択店舗INDEX(選択無し時)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintValueType		'値の持ち方（0:仕入先CD、2:仕入先CD8桁+配送店舗CD4桁、その他:エラー）
	Dim xblnDebugMode		'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx

    Dim xObjSelectItem

    'タイムアウト秒数
    Const P_CON_DB_COMMAND_TIMEOUT = 60

    'サブクエリの準備
	Set xObjSelectItem = New Argument_TenpoShiyoShokuzai
	xObjSelectItem.Select_ShiiresakiItem = True
	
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
	xstrSelTenpoIndex			= cfRequestToCStr("strSelTenpoIndex")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示仕入先リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(CalendarShiiresakiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList

    xSql = ""
    If xstrSelTenpoIndex <> 0 or (CInt(xintMode) = G_CON_FC_MODE_NORMAL And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
        '店舗が選択無し以外の場合
        xSql = xSql & " SELECT "
        xSql = xSql & "      M_店舗仕入先選択.仕入先CD AS コード "
        xSql = xSql & "     ,M_企業仕入先.仕入先略称 AS 名称 "
        xSql = xSql & "     ,M_店舗仕入先選択.店舗CD "
        xSql = xSql & "     ,1 AS 表示順 "
        xSql = xSql & " FROM M_企業仕入先"
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & "         SELECT * "
        xSql = xSql & "         FROM M_店舗仕入先選択 "
        xSql = xSql & "         WHERE 店舗CD <> 0 "
        xSql = xSql & "     ) M_店舗仕入先選択 "
        xSql = xSql & "     ON  M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
        xSql = xSql & "     AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
        If CInt(xintMode) = G_CON_FC_MODE_NORMAL And (Trim(Session("wk_ComType")) = CON_TENPO) Then
	        '店舗ユーザ
	        xSql = xSql & " AND M_店舗仕入先選択.企業CD = ?"
	        xSql = xSql & " AND M_店舗仕入先選択.店舗CD = ?"
	        Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
	        Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
        Else
            xSql = xSql & " INNER JOIN ( "
	        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpoIndex, xParameterList)
	        xSql = xSql & " ) AS WK_店舗"
	        xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗仕入先選択.企業CD"
	        xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
	    End If
        xSql = xSql & " WHERE M_企業仕入先.発注未使用区分 = 0"
        xSql = xSql & "   AND M_店舗仕入先選択.取引終了日 >= ?"
        Call xParameterList.AddVarchar(xstrKitenDay,10)	            '基点日…Varchar(10)
    Else
        '店舗が選択無しの場合
	    If CInt(xintMode) = G_CON_FC_MODE_SVR Then
    	    'SVRログイン
            xSql = xSql & " SELECT DISTINCT M_店舗仕入先選択.仕入先CD AS コード, M_企業仕入先.仕入先略称, 0 AS 店舗CD, 1 AS 表示順"
            xSql = xSql & " FROM M_企業仕入先"
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM M_店舗仕入先選択 "
            xSql = xSql & "         WHERE 店舗CD <> 0 "
            xSql = xSql & "     ) M_店舗仕入先選択 "
            xSql = xSql & "     ON  M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
            xSql = xSql & "     AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, G_CON_TENPO_KBN_ALL, xstrKitenDay, xlngSelKigyoCd, 0, xParameterList)
            xSql = xSql & " ) AS WK_店舗"
	        xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗仕入先選択.企業CD"
	        xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
            xSql = xSql & " WHERE M_企業仕入先.発注未使用区分 = 0"
            xSql = xSql & "   AND M_店舗仕入先選択.取引終了日 >= ?"
            Call xParameterList.AddVarchar(xstrKitenDay,10)	            '基点日…Varchar(10)
    	Else
            xSql = xSql & " SELECT DISTINCT M_店舗仕入先選択.仕入先CD AS コード, M_企業仕入先.仕入先略称, 0 AS 店舗CD, 1 AS 表示順"
            xSql = xSql & " FROM M_企業仕入先"
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & "         SELECT * "
            xSql = xSql & "         FROM M_店舗仕入先選択 "
            xSql = xSql & "         WHERE 店舗CD <> 0 "
            xSql = xSql & "     ) M_店舗仕入先選択 "
            xSql = xSql & "     ON  M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
            xSql = xSql & "     AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
            xSql = xSql & " INNER JOIN ( "
            xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, G_CON_TENPO_KBN_ALL, xstrKitenDay, xlngSelKigyoCd, 0, xParameterList)
            xSql = xSql & " ) AS WK_店舗"
	        xSql = xSql & "     ON  WK_店舗.企業CD = M_店舗仕入先選択.企業CD"
	        xSql = xSql & "     AND WK_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
            xSql = xSql & " WHERE M_企業仕入先.企業CD = ?"
            xSql = xSql & "   AND M_企業仕入先.発注未使用区分 = 0"
            xSql = xSql & "   AND M_店舗仕入先選択.取引終了日 >= ?"
            If CInt(xintMode) = G_CON_FC_MODE_NORMAL Then
                '通常ログイン時はログイン企業CD
	            Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
	        Else
	            '上記以外は選択企業CD
	            Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	        '企業CD…Numeric(8, 0)
	        End If
            Call xParameterList.AddVarchar(xstrKitenDay,10)	            '基点日…Varchar(10)
    	End If
    End If	

    '配送部門(配送店舗設定)
    xSql = xSql & " UNION"
    xSql = xSql & " SELECT "
    xSql = xSql & "     100000000 + M_店舗.店舗CD   AS コード "
    xSql = xSql & "    ,'(配送)' + M_店舗.店舗名称  AS 名称 "
    xSql = xSql & "    ,M_店舗.店舗CD "
    xSql = xSql & "    ,2 AS 表示順 "
    xSql = xSql & " FROM M_店舗 "
    xSql = xSql & " INNER JOIN M_配送店舗設定  "
    xSql = xSql & "     ON M_配送店舗設定.企業CD = M_店舗.企業CD  "
    xSql = xSql & "    AND M_配送店舗設定.配送部門CD = M_店舗.店舗CD  "
    If CInt(xintMode) = G_CON_FC_MODE_NORMAL And (Trim(Session("wk_ComType")) = CON_TENPO) Then
        '店舗ユーザ
        xSql = xSql & " AND M_店舗.企業CD = ?"
        xSql = xSql & " AND M_店舗.店舗CD <> ?"
        xSql = xSql & " AND M_配送店舗設定.店舗CD = ? "
        xSql = xSql & " AND M_店舗.店舗区分 = 2"
        Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
        Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
        Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
    Else
        xSql = xSql & " INNER JOIN ( "
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpoIndex, xParameterList)
        xSql = xSql & " ) AS WK_店舗H "
        xSql = xSql & "     ON  WK_店舗H.企業CD = M_店舗.企業CD "
        xSql = xSql & "     AND WK_店舗H.店舗CD <> M_店舗.店舗CD "
        xSql = xSql & "     AND WK_店舗H.店舗CD = M_配送店舗設定.店舗CD "
        xSql = xSql & " WHERE M_店舗.店舗区分 = 2 "
    End If

    '配送部門(企業食材で配送部門設定あり)
    xSql = xSql & " UNION"
    xSql = xSql & " SELECT "
    xSql = xSql & "      100000000 + 配送部門CD AS コード "
    xSql = xSql & "     ,'(配送)' + 店舗名称 AS 名称 "
    xSql = xSql & "     ,WK_配送.配送部門CD "
    xSql = xSql & "    ,2 AS 表示順 "
    xSql = xSql & " FROM ( "
    xSql = xSql & "     SELECT "
    xSql = xSql & "          M_企業食材.企業CD "
    xSql = xSql & "         ,M_企業食材.配送部門CD "
    xSql = xSql & "     FROM M_企業食材 "
    If CInt(xintMode) = G_CON_FC_MODE_NORMAL And (Trim(Session("wk_ComType")) = CON_TENPO) Then
        '店舗ユーザ
        xSql = xSql & "     WHERE M_企業食材.配送部門CD <> 0 "
        xSql = xSql & "       AND M_企業食材.企業CD = ?"
        Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
    Else
        xSql = xSql & "     WHERE M_企業食材.配送部門CD <> 0 "
        xSql = xSql & "     AND EXISTS ( "
        xSql = xSql & "          SELECT *  "
        xSql = xSql & "          FROM ( "
        xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpoIndex, xParameterList)
        xSql = xSql & "         ) WK_店舗"
        xSql = xSql & "         WHERE WK_店舗.企業CD = M_企業食材.企業CD"
        xSql = xSql & "     ) "
    End If
    xSql = xSql & "     GROUP BY M_企業食材.企業CD, M_企業食材.配送部門CD "
    xSql = xSql & " ) WK_配送 "
    xSql = xSql & " INNER JOIN ( "
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, G_CON_TENPO_KBN_HAISOU, xstrKitenDay, xlngSelKigyoCd, 0, xParameterList)
    xSql = xSql & " ) AS WK_店舗"
    xSql = xSql & "     ON  WK_店舗.企業CD = WK_配送.企業CD"
    xSql = xSql & "     AND WK_店舗.店舗CD = WK_配送.配送部門CD"

    xSql = xSql & " ORDER BY 表示順, 店舗CD, コード"
    xParameterList.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(CalendarShiiresakiSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
	End If
	Set xParameterList = Nothing

	Set xObjSelectItem = Nothing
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
			Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
'			Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_NAME
'				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & xDataListTbl(1, xIdx)
'				xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
'				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
'			Case G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU
'				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(2, xIdx), 4)
'				If CStr(xDataListTbl(2, xIdx)) = "0" Then
'					xText  = xDataListTbl(1, xIdx)
'				Else
'					xText  = "(配送)" & xDataListTbl(1, xIdx)
'				End If
'				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>

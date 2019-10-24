<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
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
'*                  : Rev 14.12.8  INCLUDE対応 by  末永
'*                  : Rev 15.1.29  「NoSelectLabelType」「OneDataAutoSelected」オプションを追加 by 吉村
'*                  : Rev 15.7.2   未設定を表示(不具合対応) by tamura
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*				    : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			    'セレクトボックスのID
	Dim xintMode				    'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		    'ログオン企業CD
	Dim xstrLogonUserId			    'ログオンユーザID
	Dim xintTenpoKubun			    '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			    '基点日
	Dim xlngSelKigyoCd			    '選択企業CD(選択無し時0)
	Dim xstrSelTenpo			    '選択店舗(選択無し時0)
	Dim xintFlgNoSelect			    '選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
	Dim xintNoSelectLabelType	    '選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintEnableNoConfig		    '未設定有効化フラグ(0:「未設定」を表示しない 1:「未設定」を表示する)
	Dim xintNoDataToNoConfig	    'データ無し時未設定フラグ(0:設定OFF 1:データ無し時「未設定」のみを表示する)
	Dim xintOneDataAutoSelected	    '単一時自動セレクトフラグ(0:設定OFF 1:データが１つの場合はそのデータのみになる)
	Dim xintValueType			    '値の持ち方（0:部門CD、1:部門CD4桁+部門名称、その他:エラー）
	Dim xblnDebugMode			    'デバッグモードフラグ
    Dim xintHaisouFurikaeTenpoFlg   '配送部門振替店舗制御フラグ
    Dim xlngLogonTenpoCd            'ログオン店舗CD
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
    Dim xResultCode
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCLng("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCLng("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelTenpo				= cfRequestToCStr("strSelTenpo")
	xintFlgNoSelect				= cfRequestToCLng("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCLng("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintEnableNoConfig			= cfRequestToCLng("intEnableNoConfig", 0)
	xintNoDataToNoConfig		= cfRequestToCLng("intNoDataToNoConfig", 0)
	xintOneDataAutoSelected		= cfRequestToCLng("intOneDataAutoSelected", 0)
	xintValueType				= cfRequestToCLng("intValueType", G_CON_BUMON_SELECT_VALUE_TYPE_CODE)
    xintHaisouFurikaeTenpoFlg   = cfRequestToCLng("intHaisouFurikaeTenpoFlg", 0)
    xlngLogonTenpoCd            = cfRequestToCLng("lngLoginTenpoCd", 0)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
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
			Err.Raise 9999, , "Session Timeout"
		End If
		
		Set xParameterList = New ParameterList

        '店舗ログオン かつ ログオン店舗の店舗区分が配送部門 で 配送部門振替店舗制御フラグが1（使用する）の場合
        'G_在庫照会対象店舗部門Fのデータが存在する場合
        If xintHaisouFurikaeTenpoFlg = 1 Then
            'G_在庫照会対象店舗部門Fの部門＋ログイン店舗の部門
		    xSql = " SELECT DISTINCT"
		    xSql = xSql & " [部門CD]"
		    xSql = xSql & ",[部門名称]"
		    xSql = xSql & ",[部門CD] SELECT_VALUE"
		    xSql = xSql & "  FROM [M_部門]"
		    xSql = xSql & " WHERE [企業CD] = ?"
	        Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		    xSql = xSql & "   AND [店舗CD] = ?"
	        Call xParameterList.AddNumeric(xlngLogonTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
		    xSql = xSql & "   AND EXISTS "
		    xSql = xSql & "   (SELECT * FROM ("
		    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
		    xSql = xSql & "   ) AS [WK_店舗]"
		    xSql = xSql & "     WHERE [WK_店舗].[企業CD] = [M_部門].[企業CD]"
		    xSql = xSql & "       AND [WK_店舗].[店舗CD] = [M_部門].[店舗CD]"
		    xSql = xSql & "   )"
		    xSql = xSql & "   AND [終了日付] >= ?"
		    Call xParameterList.AddVarchar(xstrKitenDay, 10)	'終了日付…Varchar(10)
		    xSql = xSql & " UNION "
		    xSql = xSql & " SELECT DISTINCT"
		    xSql = xSql & " [部門CD]"
		    xSql = xSql & ",[部門名称]"
		    xSql = xSql & ",[部門CD] SELECT_VALUE"
		    xSql = xSql & " FROM [M_部門]"
		    xSql = xSql & " LEFT JOIN [G_在庫照会対象店舗部門F]"
            xSql = xSql & "  ON [G_在庫照会対象店舗部門F].[基準企業CD]     = [M_部門].[企業CD]"
            xSql = xSql & " AND [G_在庫照会対象店舗部門F].[表示対象店舗CD] = [M_部門].[店舗CD]"

		    xSql = xSql & " WHERE [G_在庫照会対象店舗部門F].[基準企業CD] = ?"
	        Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		    xSql = xSql & "   AND [G_在庫照会対象店舗部門F].[基準店舗CD] = ?"
	        Call xParameterList.AddNumeric(xlngLogonTenpoCd, 4, 0)			'店舗CD:Numeric(4, 0)
		    xSql = xSql & "   AND EXISTS "
		    xSql = xSql & "       (SELECT * FROM ("
		    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
		    xSql = xSql & "       ) AS [WK_店舗]"
		    xSql = xSql & "         WHERE [WK_店舗].[企業CD] = [G_在庫照会対象店舗部門F].[基準企業CD]"
		    xSql = xSql & "           AND [WK_店舗].[店舗CD] = [G_在庫照会対象店舗部門F].[表示対象店舗CD]"
		    xSql = xSql & "       )"
		    xSql = xSql & "   AND [終了日付] >= ?"
		    Call xParameterList.AddVarchar(xstrKitenDay, 10)	'終了日付…Varchar(10)

		    xSql = xSql & " ORDER BY"
		    xSql = xSql & " [部門CD]"
		    xSql = xSql & ",[部門名称]"	
        Else
		    xSql = "SELECT DISTINCT"
		    xSql = xSql & " [部門CD]"
		    xSql = xSql & ",[部門名称]"
		    xSql = xSql & ",[部門CD] SELECT_VALUE"
		    xSql = xSql & " FROM [M_部門]"
		    xSql = xSql & " WHERE EXISTS "
		    xSql = xSql & "(SELECT * FROM ("
		    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
		    xSql = xSql & ") AS WK_店舗"
		    xSql = xSql & " WHERE WK_店舗.企業CD = [M_部門].[企業CD]"
		    xSql = xSql & " AND WK_店舗.店舗CD = [M_部門].[店舗CD]"
		    xSql = xSql & ")"
		    xSql = xSql & " AND [終了日付] >= ?"
		    Call xParameterList.AddVarchar(xstrKitenDay, 10)	'終了日付…Varchar(10)
            if xintEnableNoConfig = 1 then
                xSql = xSql & " "
                xSql = xSql & "UNION ALL"
                xSql = xSql & " "
                xSql = xSql & "SELECT"
                xSql = xSql & " -1 AS [部門CD]"
                xSql = xSql & ",'未設定' AS [部門名称]"
                xSql = xSql & ",'-1' AS SELECT_VALUE"
            end if
		    xSql = xSql & " ORDER BY"
		    xSql = xSql & " [部門CD]"
		    xSql = xSql & ",[部門名称]"	
        End If

		'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl,"(BumonSelect_ajax.asp)", "tgf430", xblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
        Case Else
			Set xParameterList = Nothing
			Call cfCloseDatabase
            Response.Clear()
            Response.Write(cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG))
			Err.Raise 9999, , "Session Timeout"
		End Select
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

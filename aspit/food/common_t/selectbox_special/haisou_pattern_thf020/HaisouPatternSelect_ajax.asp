<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/haisou_pattern_thf020/HaisouPatternSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : HaisouPatternSelect_ajax.asp
'*  機能概要        : 配送パターンセレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.11.29  No.13_001 新受発注システム 新規作成 by 吉村
'*                  : Rev 14. 6.18  店舗セレクト対応  by 安田
'*                  : Rev 21.8.11   No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMode				'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xstrLogonUserId			'ログオンユーザID
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xlngKigyoCd				'選択企業CD
	Dim xintTenpoCd				'選択店舗CD
	Dim xlngTenpoIndex			'選択店舗Index
	Dim xlngShiiresakiCd		'選択仕入先CD(選択無し時0)
	Dim xlngTenpoCd				'選択店舗CD
	Dim xstrCreateDate			'ワーク作成日時
	Dim xstrHacchuDate			'発注日
	Dim xstrHacchuSoutei		'発注想定日
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(0:"選択無し"、1:"指定無し")
	Dim xintValueType			'値の持ち方（0:配送パターンCD、1:企業CD8桁+仕入先CD8桁+配送パターンCD4桁、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ

    Dim xWorkCreateDateTime_THF100      'ワーク作成日時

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
	xlngKigyoCd					= cfRequestToCLng("lngKigyoCd", 0)
	xintTenpoCd					= cfRequestToCInt("intTenpoCd", 0)
	xlngTenpoIndex				= cfRequestToCInt("lngTenpoIndex", 0)
	xlngShiiresakiCd			= cfRequestToCCur("lngShiiresakiCd", 999999999)
	xstrCreateDate				= cfRequestToCStr("strCreateDate")
	xstrHacchuDate				= cfRequestToCStr("strHacchuDate")
	xstrHacchuSoutei			= cfRequestToCStr("strHacchuSoutei")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)

    xWorkCreateDateTime_THF100    = cfRequestToCStr("strWorkCreateDateTime_THF100")
	
	'--------------------------------------------------------
	' 表示配送パターンリスト取得
	'--------------------------------------------------------
'If xlngShiiresakiCd <> 0 Then
If CInt(Request("intShiiresakiKubun")) <> 0 Then
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(HaisouPatternSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Dim xTempTenpoCD
	If xintTenpoCd = 0 Then
		'店舗セレクトの選択店舗表示順から店舗CDを取得する
        xTempTenpoCD = cfGetTenpoCd_Param(xintMode,xlngLogonKigyoCd,xstrLogonUserId,xintTenpoKubun,xstrHacchuSoutei,xlngLogonKigyoCd,xlngTenpoIndex,xblnDebugMode)
    Else
        xTempTenpoCD = xintTenpoCd
    End If
	
	Set xParameterList = New ParameterList
    Select Case CInt(Request("intShiiresakiKubun")) '仕入先区分(0:選択無し、1:仕入先、2:配送部門)
    Case 1
        xSql = ""
	    xSql = xSql & "SELECT DISTINCT"
	    xSql = xSql & " 0 AS 区分"
	    xSql = xSql & ",0 AS 配送部門CD"
	    xSql = xSql & ",[M_配送基本2014].[仕入先CD]"
	    xSql = xSql & ",[M_配送基本2014].[配送ﾊﾟﾀｰﾝCD]"
	    xSql = xSql & ",ISNULL([M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '基本配送') AS 名称"

	    xSql = xSql & " FROM [M_配送基本2014] WITH(NOLOCK)"

        If Len(xWorkCreateDateTime_THF100) Then
            xSql = xSql & "    INNER JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            WH_発注状況一覧2014  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            WH_発注状況一覧2014.作成日時 = ? "
            xSql = xSql & "            AND WH_発注状況一覧2014.AspitID = ? "
            xSql = xSql & "            AND WH_発注状況一覧2014.選択 = 1  "
            xSql = xSql & "    ) AS WH_指定仕入先  "
            xSql = xSql & "        ON M_配送基本2014.仕入先CD = WH_指定仕入先.仕入先CD "
            xSql = xSql & "        AND M_配送基本2014.配送ﾊﾟﾀｰﾝCD = WH_指定仕入先.配送ﾊﾟﾀｰﾝCD "
            Call xParameterList.AddVarchar(xWorkCreateDateTime_THF100, 19) '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)         'AspitID
        End If

	    xSql = xSql & " LEFT JOIN [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	    xSql = xSql & " ON [M_仕入先配送ﾊﾟﾀｰﾝ].[企業CD] = [M_配送基本2014].[企業CD]"
	    xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
	    xSql = xSql & " AND [M_仕入先配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = [M_配送基本2014].[配送ﾊﾟﾀｰﾝCD]"

	    xSql = xSql & " WHERE EXISTS "
	    xSql = xSql & "(SELECT * FROM [M_企業仕入先] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_企業仕入先].[企業CD] = [M_配送基本2014].[企業CD]"
	    xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
	    xSql = xSql & ")"

	    xSql = xSql & " AND EXISTS "
	    xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_配送基本2014].[企業CD]"
	    xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
	    xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] = ?"
	    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
	    xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = ?"
	    Call xParameterList.AddNumeric(xTempTenpoCD, 4, 0)			'店舗CD…Numeric(4, 0)
	    If xlngShiiresakiCd < 999999999 Then
		    xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = ?"
		    Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	    ElseIf (xstrCreateDate <> "" And xstrHacchuDate <> "") Then
		    xSql = xSql & " AND EXISTS "
		    xSql = xSql & "(SELECT * FROM [WH_発注状況一覧2014] WITH(NOLOCK)"
		    xSql = xSql & " WHERE [WH_発注状況一覧2014].[作成日時] = ?"
		    Call xParameterList.AddVarchar(xstrCreateDate, 19)		'作成日時…Varchar(19)
		    xSql = xSql & " AND [WH_発注状況一覧2014].[AspitID] = ?"
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)  'AspitID…Nvarchar(60)
		    xSql = xSql & " AND [WH_発注状況一覧2014].[発注日] = ?"
		    Call xParameterList.AddVarchar(xstrHacchuDate, 8)		'発注日…Varchar(8)
		    xSql = xSql & " AND [WH_発注状況一覧2014].[選択] = 1"
		    xSql = xSql & " AND [WH_発注状況一覧2014].[仕入先CD] <> 999999999"
		    xSql = xSql & " AND [WH_発注状況一覧2014].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
		    xSql = xSql & ")"
	    Else
		    xSql = xSql & " AND [M_店舗仕入先選択].[取引終了日] >= ?"
		    Call xParameterList.AddVarchar(xstrHacchuSoutei, 10)	'取引終了日…Varchar(10)
	    End If
	    xSql = xSql & ")"

	    xSql = xSql & " AND (([M_配送基本2014].[営業所CD] = 0 AND [M_配送基本2014].[店舗CD] = 0)"
	    xSql = xSql & " OR [M_配送基本2014].[店舗CD] = ?"
	    Call xParameterList.AddNumeric(xTempTenpoCD, 4, 0)			'店舗CD…Numeric(4, 0)
	    xSql = xSql & " OR EXISTS "
	    xSql = xSql & "(SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
	    xSql = xSql & " WHERE [M_仕入先営業所設定].[企業CD] = [M_配送基本2014].[企業CD]"
	    xSql = xSql & " AND [M_仕入先営業所設定].[仕入先CD] = [M_配送基本2014].[仕入先CD]"
	    xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = [M_配送基本2014].[営業所CD]"
	    xSql = xSql & " AND [M_仕入先営業所設定].[企業CD] = ?"
	    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
	    xSql = xSql & " AND [M_仕入先営業所設定].[店舗CD] = ?"
	    Call xParameterList.AddNumeric(xTempTenpoCD, 4, 0)			'店舗CD…Numeric(4, 0)
	    xSql = xSql & ")"
	    xSql = xSql & ")"
    Case 2
        xSql = xSql & "SELECT "
        xSql = xSql & "      1                                                 AS 区分 "
        xSql = xSql & "    , [M_配送部門用配送基本2014].[配送部門CD] "
        xSql = xSql & "    , 0                                                 AS 仕入先CD "
        xSql = xSql & "    , [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "    , ISNULL([M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '基本配送') AS 名称  "
        xSql = xSql & "FROM "
        xSql = xSql & "    [M_配送部門用配送基本2014]  "
        xSql = xSql & "    LEFT JOIN [M_配送ﾊﾟﾀｰﾝ] WITH (NOLOCK)  "
        xSql = xSql & "        ON [M_配送ﾊﾟﾀｰﾝ].[企業CD] = [M_配送部門用配送基本2014].[企業CD]  "
        xSql = xSql & "        AND [M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝCD] = [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD]  "
        If Len(xWorkCreateDateTime_THF100) Then
            xSql = xSql & "    INNER JOIN (  "
            xSql = xSql & "        SELECT "
            xSql = xSql & "              *  "
            xSql = xSql & "        FROM "
            xSql = xSql & "            WH_発注状況一覧2014  "
            xSql = xSql & "        WHERE "
            xSql = xSql & "            WH_発注状況一覧2014.作成日時 = ? "
            xSql = xSql & "            AND WH_発注状況一覧2014.AspitID = ? "
            xSql = xSql & "            AND WH_発注状況一覧2014.選択 = 1 "
            Call xParameterList.AddVarchar(xWorkCreateDateTime_THF100, 19) '作成日時
            Call xParameterList.AddVarchar(SESSION("AspitID"), 60)         'AspitID
            xSql = xSql & "    ) AS WH_指定仕入先  "
            xSql = xSql & "        ON M_配送部門用配送基本2014.企業CD = WH_指定仕入先.企業CD  "
            xSql = xSql & "        AND M_配送部門用配送基本2014.配送部門CD = WH_指定仕入先.配送部門CD  "
            xSql = xSql & "        AND M_配送部門用配送基本2014.配送ﾊﾟﾀｰﾝCD = WH_指定仕入先.配送ﾊﾟﾀｰﾝCD  "
        End If
        xSql = xSql & "WHERE "
        xSql = xSql & "    [M_配送部門用配送基本2014].[企業CD] = ? "
        xSql = xSql & "    AND [M_配送部門用配送基本2014].[配送部門CD] = ? "
        xSql = xSql & "GROUP BY "
        xSql = xSql & "    [M_配送部門用配送基本2014].[配送部門CD] "
        xSql = xSql & "    , [M_配送部門用配送基本2014].[配送ﾊﾟﾀｰﾝCD] "
        xSql = xSql & "    , ISNULL([M_配送ﾊﾟﾀｰﾝ].[配送ﾊﾟﾀｰﾝ名称], '基本配送')  "
	    Call xParameterList.AddNumeric(xlngKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
	    Call xParameterList.AddNumeric(xlngShiiresakiCd, 4, 0)		'配送部門CD…Numeric(4, 0)
    End Select
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    区分 "
    xSql = xSql & "    , 配送部門CD "
    xSql = xSql & "    , 仕入先CD "
    xSql = xSql & "    , 配送ﾊﾟﾀｰﾝCD "
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HaisouPatternSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	
	If xintFlgNoSelect = 1 Then
		'先頭の選択無し<option>を作成
			xValue = ""
			xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(3, xIdx)
				xText  = xDataListTbl(4, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_KUBUN_BUMON_SHIIRESAKI_PATTERN
				xValue = xDataListTbl(0, xIdx) & Right("0000" & xDataListTbl(1, xIdx), 4) & Right("00000000" & xDataListTbl(2, xIdx), 8) & Right("0000" & xDataListTbl(3, xIdx), 4)
				xText  = xDataListTbl(4, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>

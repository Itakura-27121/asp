<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="./HacchuSakiShiiresakiText_js.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuSakiShiiresakiText_ajax.asp
'*  機能概要        : 発注先仕入先(仕入先発注用)セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.2.20  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrTextFieldId			'テキスト検索のID
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xstrCode				'コード
	Dim xintValueType			'値の持ち方（0:発注先仕入先CD、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xCode
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrTextFieldId				= cfRequestToCStr("strTextFieldId")
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCInt("intLogonEigyoshoCd", 0)
	xstrCode					= cfRequestToCStr("strCode")
	xintValueType				= cfRequestToCInt("intValueType", G_CON_HACCHU_SAKI_SHIIRESAKI_TEXT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 発注先仕入先取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuSakiShiiresakiText_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & ",ISNULL(自社管理情報.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD])"
	xSql = xSql & " FROM [M_仕入先発注_仕入先関連] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_仕入先] WITH(NOLOCK)"
	xSql = xSql & " ON [M_仕入先].[仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 自社管理情報 WITH(NOLOCK)"
	xSql = xSql & " ON 自社管理情報.[仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	xSql = xSql & " AND 自社管理情報.[取引仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " WHERE [M_仕入先発注_仕入先関連].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & " AND ISNULL(自社管理情報.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD]) = ?"
	Call xParameterList.AddVarchar(xstrCode, 20)				'取引仕入先自社管理CD…Varchar(20)
	xSql = xSql & " AND EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [M_仕入先発注_仕入先関連].[発注先仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元仕入先CD] = [M_仕入先発注_仕入先関連].[発注元仕入先CD]"
	If xintLogonEigyoshoCd > 0 Then
		xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = ?"
		Call xParameterList.AddNumeric(xintLogonEigyoshoCd, 3, 0)	'営業所CD…Numeric(3, 0)
	End If
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " ISNULL(自社管理情報.[取引仕入先自社管理CD], [M_仕入先発注_仕入先関連].[発注先仕入先CD])"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuSakiShiiresakiText_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
	End If
	Set xParameterList = Nothing
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 結果JSON返却
	'--------------------------------------------------------
	Dim xstrLabel
	Dim xstrOptions
	xstrLabel = ""
	If xDataListCnt = 1 Then
		xstrLabel = xDataListTbl(1, 0)
		xstrOptions = "<option value='" & xDataListTbl(0, 0) & "' selected>" & xDataListTbl(1, 0) & "</option>"
	Else
		xstrOptions = "<option value='' selected></option>"
		If xDataListCnt > 0 Then
			xstrLabel = xDataListTbl(1, 0)
			For xIdx = 0 To xDataListCnt - 1
				xstrOptions = xstrOptions & "<option value='" & xDataListTbl(0, xIdx) & "'>" & xDataListTbl(1, xIdx) & "</option>"
			Next
		End If
	End If
	
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strLabel"			: "<% = xstrLabel %>",
"strOptions"		: "<% = xstrOptions %>",
"intDataListCnt"	: "<% = xDataListCnt %>"
}

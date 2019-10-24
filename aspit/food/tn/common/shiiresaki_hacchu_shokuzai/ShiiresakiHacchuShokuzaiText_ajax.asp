<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->       <%' 共通 %>
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->    <%' 共通(JavaScript) %>
<!--#INCLUDE FILE="../../../../food/tn/common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/tn/common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiText_js.asp"-->
<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuShokuzaiText_ajax.asp
'*  機能概要        : 食材(仕入先発注用)ラベルを変更する
'*  備考            : 
'*  更新履歴        : Rev14.4.22 No.12_012 国分(受発注) 新規作成 by 森川
'*                  : Rev17.1.6  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrTextFieldId			'テキスト検索のID
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xstrCode				'コード
	Dim xintValueType			'値の持ち方（0:仕入先食材CD、その他:エラー）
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
		Call csOutputLogTxt(err.number, "cfConnectDatabase(ShiiresakiHacchuShokuzaiText_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[M_業者食材].[食材名]"
	xSql = xSql & " FROM [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_業者食材].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = ?"
	Call xParameterList.AddVarchar(xstrCode, 20)				'仕入先食材CD…Varchar(20)
	If xintLogonEigyoshoCd >= 0 Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_仕入先営業所設定] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_仕入先営業所設定].[仕入先CD] = [M_業者食材].[仕入先CD]"
		xSql = xSql & " AND [M_仕入先営業所設定].[営業所CD] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(xintLogonEigyoshoCd, 8, 0)	'営業所CD…Numeric(8, 0)
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_業者食材].[仕入先CD]"
	xSql = xSql & ",[M_業者食材].[仕入先食材CD]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(ShiiresakiHacchuShokuzaiText_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	xstrLabel = ""
	If xDataListCnt > 0 Then
		xstrLabel = xDataListTbl(1, 0)
	End If
	
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strLabel"			: "<% = xstrLabel %>"
}

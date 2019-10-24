<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf000/const.asp"-->
<!--#INCLUDE FILE="../tnf000/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : insertRecord_layer_ajax_validate_shiiresaki.asp
'*  機能概要    : 食材コード無し行追加レイヤー発注先仕入先変更時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 15.4.23   No.14_048 国分受発注４次 Include対応 by 藤本
'************************************************************************
	'■変数宣言
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_ValidateShiiresaki()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call asCreateJSON_ValidateShiiresaki()
	
Sub asMain_ValidateShiiresaki()
'************************************************************************
'*  関数名      : Sub asMain_ValidateShiiresaki()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xlngHacchusakiShiiresakiCd
	Dim xlngKigyo
	Dim xintTenpo
	Dim xSql
	Dim xParameterList
	
	xlngHacchusakiShiiresakiCd	 = apRequestDataMap.GetLng("lngHacchusakiShiiresakiCd", 0)
	xlngKigyo					 = apRequestDataMap.GetLng("lngKigyo", 0)
	xintTenpo					 = apRequestDataMap.GetInt("intTenpo", 0)
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT * FROM [M_仕入先発注_締設定] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	xSql = xSql & " AND [発注元営業所CD] = ?"
	xSql = xSql & " AND [発注先仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'発注元仕入先CD, numeric(8, 0)
	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)			'発注元営業所CD, numeric(3, 0)
	Call xParameterList.AddNumeric(xlngHacchusakiShiiresakiCd, 8, 0)	'発注先仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND (EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注元仕入先CD] = [M_仕入先発注_締設定].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = [M_仕入先発注_締設定].[発注元営業所CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先仕入先CD] = [M_仕入先発注_締設定].[発注先仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = [M_仕入先発注_締設定].[発注先営業所CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注不可ﾌﾗｸﾞ] = 0"
	Call xParameterList.AddNumeric(xlngKigyo, 8, 0)						'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)						'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & ")"
	xSql = xSql & " OR EXISTS"
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注元仕入先CD] = [M_仕入先発注_締設定].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = [M_仕入先発注_締設定].[発注元営業所CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = 0"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = 0"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先仕入先CD] = [M_仕入先発注_締設定].[発注先仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先営業所CD] = [M_仕入先発注_締設定].[発注先営業所CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注不可ﾌﾗｸﾞ] = 0"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注元仕入先CD] = [M_仕入先発注_締設定].[発注元仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = [M_仕入先発注_締設定].[発注元営業所CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先企業CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[納品先店舗CD] = ?"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注先仕入先CD] = [M_仕入先発注_締設定].[発注先仕入先CD]"
	Call xParameterList.AddNumeric(xlngKigyo, 8, 0)						'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)						'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & ")"
	xSql = xSql & " AND [祝日受注配送フラグ] = 0"
	xSql = xSql & " AND NOT EXISTS "
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] AS 店舗発注不可設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 店舗発注不可設定.[発注元仕入先CD] = [M_仕入先発注_締設定].[発注元仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注元営業所CD] = [M_仕入先発注_締設定].[発注元営業所CD]"
	xSql = xSql & " AND 店舗発注不可設定.[納品先企業CD] = ?"
	xSql = xSql & " AND 店舗発注不可設定.[納品先店舗CD] = ?"
	xSql = xSql & " AND 店舗発注不可設定.[発注先仕入先CD] = [M_仕入先発注_締設定].[発注先仕入先CD]"
	xSql = xSql & " AND 店舗発注不可設定.[発注不可ﾌﾗｸﾞ] = 1"
	Call xParameterList.AddNumeric(xlngKigyo, 8, 0)						'納品先企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(xintTenpo, 4, 0)						'納品先店舗CD:Numeric(4, 0)
	xSql = xSql & ")"
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "asMain_ValidateShiiresaki(insertRecord_layer_ajax_validate_shiiresaki.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintResultCode = G_CON_RESULT_CODE_NG
	Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
	Case Else
		'SQL_SUCCESS
		apintResultCode = P_CON_RESULT_CODE_UNABLED
	End Select
	Set xParameterList = Nothing
	
End Sub


Sub asCreateJSON_ValidateShiiresaki()
'************************************************************************
'*  関数名      : Sub asCreateJSON_ValidateShiiresaki()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		xMessage = ""
	Case P_CON_RESULT_CODE_UNABLED
		xMessage = "選択された仕入先は指定納品日に納品を行う事はできません"
	Case Else
		'エラーを無視する
		xMessage = ""
	End Select
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"intResultCode"     : <% = apintResultCode %>,
"strResultMessage"  : "<% = xMessage %>"
}
<%
End Sub
%>

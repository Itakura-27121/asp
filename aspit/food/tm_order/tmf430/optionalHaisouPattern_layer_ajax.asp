<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf430/const.asp"-->
<!--#INCLUDE FILE="../tmf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf430/function_html.asp"-->
<!--#INCLUDE FILE="../tmf430/function_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : optionalHaisouPattern_layer_ajax.asp
'*  機能概要    : 追加配送パターン設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	'■変数宣言
	Dim xstrBtnName
	Dim xIdx

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'POSTされた値を取得
	apstrLogName	= cfRequestToCStr("strLogName")
	xstrBtnName		= cfRequestToCStr("strBtnName")
	Select Case xstrBtnName
	Case "imgAddOptionalHaisouPattern"
		aplngShiiresakiCd = cfRequestToCLng("lngShiiresakiCd", 0)
		apintHaisouPatternCd = cfRequestToCInt("intHaisouPatternCd", 0)
		apstrOptionalHaisouPattern = cfRequestToCStr("strOptionalHaisouPattern")
	Case "imgAddHonbuOptionalHaisouPattern"
		apintHaisouPatternCd = cfRequestToCInt("intHonbuHaisouPatternCd", 0)
		apstrOptionalHaisouPattern = cfRequestToCStr("strHonbuOptionalHaisouPattern")
	End Select
	apstrOptionalHaisouPattern = "," & apstrOptionalHaisouPattern & ","
	

	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Select Case xstrBtnName
	Case "imgAddOptionalHaisouPattern"
		If afGetShiiresakiHaisouPatternDataList(aparrHaisouPatternTbl, apintHaisouPatternCnt) Then
			apintDefault_ErrCd = 0
		End If
	Case "imgAddHonbuOptionalHaisouPattern"
		If afGetHaisouPatternDataList(aparrHaisouPatternTbl, apintHaisouPatternCnt) Then
			apintDefault_ErrCd = 0
		End If
	End Select
	If apintHaisouPatternCnt = 0 Then
		apintDefault_ErrCd = 9999
		Call csOutputLogDebug("(optionalHaisouPattern_layer_ajax.asp)", "M_配送ﾊﾟﾀｰﾝ:SQL_DATA_NONE", True)
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If apintDefault_ErrCd = 0 Then
		For xIdx = 0 To apintHaisouPatternCnt - 1
			If apintHaisouPatternCd = CInt(aparrHaisouPatternTbl(0, xIdx)) Then
				aparrHaisouPatternTbl(2, xIdx) = 2
			Else
				If InStr(apstrOptionalHaisouPattern, "," & aparrHaisouPatternTbl(0, xIdx) & ",") > 0 Then
					aparrHaisouPatternTbl(2, xIdx) = 1
				End If
			End If
		Next
		Call asCreateHtml_OptionalHaisouPattern_layer()
	Else
		%>
		<!--#INCLUDE FILE="./error.asp"-->
		<%
	End If
	
Function afGetShiiresakiHaisouPatternDataList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetShiiresakiHaisouPatternDataList
'*  機能概要    : 仕入先配送パターンデータリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xResultCode

	afGetShiiresakiHaisouPatternDataList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝCD]"
	xSql = xSql & ",[配送ﾊﾟﾀｰﾝ名称]"
	xSql = xSql & ",0 AS ステータス"
	xSql = xSql & " FROM [M_仕入先配送ﾊﾟﾀｰﾝ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [配送ﾊﾟﾀｰﾝCD]"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(aplngShiiresakiCd, 8, 0)		'仕入先CD:Numeric(8, 0)
	
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rListCnt, rListTbl, "afGetShiiresakiHaisouPatternDataList(optionalHaisouPattern_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		afGetShiiresakiHaisouPatternDataList = True
    Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
		afGetShiiresakiHaisouPatternDataList = True
    Case Else
        'SQL_NG
        apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

	Set xParameterList = Nothing
	
End Function
	
Sub asCreateHtml_OptionalHaisouPattern_layer()
'レイヤ内HTMLを作成
Dim xIdx
%>
<div id="idOptionalHaisouPatternLayerMeisaiData">
	<table class="tbl_radius tbl_shadow tbl_border" style="width:450px;">
	<colgroup>
		<col width="40px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header2 cell_center">
			対象
		</td>
		<td class="cell_header2 cell_center">
			追加配送パターン
		</td>
	</tr>
	<% For xIdx = 0 To apintHaisouPatternCnt - 1 %>
	<tr>
		<td class="sub_cell_field cell_center">
			<% If CInt(aparrHaisouPatternTbl(2, xIdx)) = 2 Then %>
			※
			<% Else %>
			<input type="checkbox" class="chkHaisouPattern_Flg" value="<% = xIdx %>"
			 <% = cfCompareToChecked(CInt(aparrHaisouPatternTbl(2, xIdx)), 1) %>
			 />
			<input type="hidden" id="hidHaisouPatternCode_<% = xIdx %>" value="<% = Trim(aparrHaisouPatternTbl(0, xIdx)) %>" />
			<input type="hidden" id="hidHaisouPatternName_<% = xIdx %>" value="<% = Trim(aparrHaisouPatternTbl(1, xIdx)) %>" />
			<% End If %>
		</td>
		<td class="sub_cell_field cell_left">
			<% If apblnConst_DebugMode Then %>
			(<% = aparrHaisouPatternTbl(0, xIdx) %>)
			<% End If %>
			<% = cfHtmlEncode(aparrHaisouPatternTbl(1, xIdx)) %>
		</td>
	</tr>
	<% Next %>
	</table>
	<table style="width:465px;">
	<tr>
		<td>※：メインの配送パターンに指定済みの配送パターン</td>
		<td>
			<img src="<% = G_CON_IMG_BTN_SUB_SETTEI %>" name="imgOptionalHaisouPatternSettei" alt="設定" class="img_right img_button" />
			<input type="hidden" id="hidHaisouPattern_BtnName" value="<% = xstrBtnName %>" />
		</td>
	</tr>
	</table>
</div>
<div id="idOptionalHaisouPatternLayerMeisaiMessage" class="nodisp" style="margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="width:465px; text-align:center;">追加配送設定を一時保存しました。</div>
</div>
<%
End Sub
%>

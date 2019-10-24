<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!-- いるやつ（確定分）-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfi50/const.asp"-->

<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->

<%
'************************************************************************
'*  ファイル名  : support_ajax_fukusha.asp
'*  機能概要    : 複写機能用ajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	'■変数宣言
	Dim apRequestDataMap
    Dim apintResultCode         '結果コード

	Dim aplngRecordCnt			'表示レコード件数
	Dim aparrRecordTbl()		'表示レコード配列

    Dim apShokuzaiCD            '食材CD
    Dim apFukushaSakiTenpoCdCSV '複写先店舗CDのCSV形式(チェックONの店舗CDがCSV形式で入る)

    'POSTされた値を取得
	Set apRequestDataMap = New RequestDataMap
	
	'POSTされた値を取得
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apShokuzaiCD				= apRequestDataMap.GetStr("strShokuzaiCD")
	apFukushaSakiTenpoCdCSV		= apRequestDataMap.GetStr("strFukushaSakiTenpoCdCSV")

	apintResultCode             = G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        Call asCreateHtml()
    Case Else
	    Response.Clear()
		Call asCreateHtml_MeisaiSearch_Error()
    End Select
	Set apRequestDataMap = Nothing

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************

	'--------------------------------------------------------
	' 食材使用不可店舗リストを取得
	'--------------------------------------------------------
	If Not afGetFoodUnavailableTenpoList() Then
		Exit Sub
	End If
	
End Sub

Function afGetFoodUnavailableTenpoList()
'************************************************************************
'*  関数名      : Function afGetFoodUnavailableTenpoList
'*  機能概要    : 食材使用不可店舗リストを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xIdx

    '共通SQL関数用
    Dim xObjArgument
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True

	afGetFoodUnavailableTenpoList = False
	
	Set xParameterList = New ParameterList
	'SQL文
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "      M_店舗.店舗CD "
    xSql = xSql & "    , M_店舗.店舗名称 "
    xSql = xSql & "FROM "
    xSql = xSql & "    M_店舗  "
    xSql = xSql & "    LEFT JOIN ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧 "
    xSql = xSql & "        ON WK_食材一覧.企業CD = M_店舗.企業CD  "
    xSql = xSql & "        AND WK_食材一覧.店舗CD = M_店舗.店舗CD  "
    xSql = xSql & "        AND WK_食材一覧.企業食材CD = ? "
	Call xParameterList.AddVarchar(apShokuzaiCD, 13)        '企業食材CD
    xSql = xSql & "        AND WK_食材一覧.開始日 <= CONVERT(VARCHAR, GETDATE(), 111)  "
    xSql = xSql & "        AND WK_食材一覧.終了日 > CONVERT(VARCHAR, GETDATE(), 111)  "
    xSql = xSql & "        AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR, GETDATE(), 111)  "
    xSql = xSql & "        AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR, GETDATE(), 111) "
    xSql = xSql & "WHERE "
    xSql = xSql & "    M_店舗.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '企業CD
    xSql = xSql & "    AND M_店舗.店舗CD IN ( "
    '複写先店舗CD
    Dim xArrayFukushaSakiTenpoCd
    xArrayFukushaSakiTenpoCd = Split(apFukushaSakiTenpoCdCSV,",")
    For xIdx = 0 To Ubound(xArrayFukushaSakiTenpoCd)
        If xIdx <> 0 Then
            xSql = xSql & "                , "
        End If
        xSql = xSql & "                ? "
        Call xParameterList.AddNumeric(xArrayFukushaSakiTenpoCd(xIdx), 4, 0)    '複写先店舗CD
    Next 
    xSql = xSql & "                )  "
    xSql = xSql & "    AND WK_食材一覧.企業食材CD IS NULL "

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetFoodUnavailableTenpoList(support_ajax_fukusha.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing
	
	afGetFoodUnavailableTenpoList = True
	
End Function

Sub asCreateHtml()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FukushaStep4()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
    Dim xIdx
%>
    <br />
    <table class="tbl_radius tbl_shadow tbl_border">
        <tr>
            <td class="cell_header cell_center" nowrap>
                店舗コード
            </td>
            <td class="cell_header cell_center" nowrap>
                店舗名
            </td>
        </tr>
        <%For xIdx = 0 To aplngRecordCnt-1 %>
            <tr>
                <td class="cell_field cell_right">
                    <%=aparrRecordTbl(0,xIdx)%>
                </td>
                <td class="cell_field">
                    <%=aparrRecordTbl(1,xIdx)%>
                </td>
            </tr>
        <%Next%>
    </table>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 田坂
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case Else
        xMessage = MSG_ERR001
    End Select

	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<div class="forMessage" style="text-align:center;"><%= xMessage %></div>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
<%	
End Sub
%>

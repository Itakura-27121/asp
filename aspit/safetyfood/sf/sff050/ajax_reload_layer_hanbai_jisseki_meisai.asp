<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_layer_hanbai_jisseki_meisai.asp
'*  機能概要	: 販売実績レイヤー(明細部)の再読込み
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xstrShiiresakiCode
	Dim xstrKaikeiTanni
	Dim xstrShishaCode
	
	'販売実績保持配列
	' 列0 : 国分商品コード
	' 列1 : 商品名漢字
	' 列2 : 商流年月
	' 列3 : 売上高
	' 列4 : バラ数量
	Dim apJissekiTbl()
	Dim apJissekiCnt
	
On Error Resume Next
	
	'POSTされた値を取得
	xstrSessionId      = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime   = Trim(CStr(Request("hidWorkDateTime")))
	xstrShiiresakiCode = Trim(CStr(Request("hidShiiresakiCode")))
	xstrKaikeiTanni    = Trim(CStr(Request("hidKaikeiTanni")))
	xstrShishaCode     = Trim(CStr(Request("hidShishaCode")))
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_sf) Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' DB接続
	'--------------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------------
	' 会計単位一覧を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT UM_K商品マスタ基本属性部.国分商品コード"
	xSql = xSql & "     , UM_K商品マスタ基本属性部.商品名漢字"
	xSql = xSql & "     , UM_K販売実績出力期間.商流年月"
	xSql = xSql & "     , SUM(IsNull(UM_K販売実績.売上高, 0)) AS 売上高"
	xSql = xSql & "     , SUM(IsNull(UM_K販売実績.バラ数量, 0)) AS バラ数量"
	xSql = xSql & "  FROM WM_DFS検索結果"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       UM_K商品マスタ基本属性部"
	xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = " & Session("wk_ComCd")
	xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = WM_DFS検索結果.グループコード"
	xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIコード"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       UM_K販売実績出力期間"
	xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = UM_K販売実績出力期間.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       UM_K販売実績"
	xSql = xSql & "    ON UM_K商品マスタ基本属性部.国分商品コード = UM_K販売実績.商品コード"
	xSql = xSql & "   AND UM_K商品マスタ基本属性部.仕入先CD = UM_K販売実績.仕入先CD"
	xSql = xSql & "   AND UM_K販売実績出力期間.商流年月 = UM_K販売実績.商流年月"
	xSql = xSql & "   AND UM_K販売実績.会計単位 = '" & xstrKaikeiTanni & "'"
	If xstrShishaCode <> "" Then
		xSql = xSql & "   AND UM_K販売実績.支社コード = '" & xstrShishaCode & "'"
	End If
	xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WM_DFS検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
	xSql = xSql & "   AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       UM_K商品マスタ基本属性部.国分商品コード"
	xSql = xSql & "     , UM_K商品マスタ基本属性部.商品名漢字"
	xSql = xSql & "     , UM_K販売実績出力期間.商流年月"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       UM_K商品マスタ基本属性部.国分商品コード"
	Select Case cfMkArraySearchDataSecond(xSql, apJissekiCnt, apJissekiTbl, False)
		Case SQL_NG
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_reload_layer_hanbai_jisseki_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Response.End
	End Select
	
	
	'--------------------------------------------------------
	' DB接続解除
	'--------------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<table class="tbl_radius tbl_shadow tbl_border" width="600px;">
<colgroup>
	<col width="200px">
	<col width="200px">
	<col width="200px">
</colgroup>
<tr>
	<td class="cell_header cell_center">計上年月</td>
	<td class="cell_header cell_center">売上金額(円)</td>
	<td class="cell_header cell_center">総バラ数量</td>
</tr>
<%
If apJissekiCnt > 0 Then
	Dim xAddClass
	Dim xTempCode
	xTempCode = ""
	For xIdx = 0 To UBound(apJissekiTbl, 2)
		If xTempCode <> apJissekiTbl(0, xIdx) Then
%>
<tr>
	<td class="cell_header cell_left" colspan="3">KK商品コード：<%= apJissekiTbl(0, xIdx)%>　<%= apJissekiTbl(1, xIdx)%></td>
</tr>
<%
			xTempCode = apJissekiTbl(0, xIdx)
		End If
		xAddClass = ""
		If (apJissekiTbl(3, xIdx) = "0") And (apJissekiTbl(4, xIdx) = "0") Then
			xAddClass  = "zero_field"
		End If
%>
<tr>
	<td class="cell_field cell_center <%= xAddClass%>"><%= Left(apJissekiTbl(2, xIdx), 4) & "年" & CInt(Right(apJissekiTbl(2, xIdx), 2)) & "月"%></td>
	<td class="cell_field cell_right  <%= xAddClass%>"><%= cfCommaEditing(apJissekiTbl(3, xIdx),0)%></td>
	<td class="cell_field cell_right  <%= xAddClass%>"><%= cfCommaEditing(apJissekiTbl(4, xIdx),0)%></td>
</tr>
<%
	Next
End If
%>
</table>

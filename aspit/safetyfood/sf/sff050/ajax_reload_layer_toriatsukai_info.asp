<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_layer_toriatsukai_info.asp
'*  機能概要	: 取扱情報の再読込み
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 19.1.7  No.18_050 国分様商品情報検索機能改修(s-892) by 松尾み
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrSessionId
	Dim xstrWorkDateTime
	Dim xstrShiiresakiCode
	Dim xstrSeqNo
	
	'商品情報保持配列
	' 列0 : 国分商品コード
	' 列1 : 商品名漢字
	' 列2 : 規格漢字
	' 列3 : 入数
	' 列4 : JIコード
	Dim apShohinTbl()
	Dim apShohinCnt
	
	
	'会計情報保持配列
	' 列0 : 会計単位
	' 列1 : 会計単位名
	Dim apKaikeiTbl()
	Dim apKaikeiCnt
	
	
On Error Resume Next
	
	'POSTされた値を取得
	xstrSessionId      = Trim(CStr(Request("hidSessionId")))
	xstrWorkDateTime   = Trim(CStr(Request("hidWorkDateTime")))
	xstrSeqNo          = Trim(CStr(Request("xSeqNo")))
	xstrShiiresakiCode = Trim(CStr(Request("hidShiiresakiCode")))
	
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
	' 商品情報を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT UM_K商品マスタ基本属性部.国分商品コード"
	xSql = xSql & "     , UM_K商品マスタ基本属性部.商品名漢字"
	xSql = xSql & "     , UM_K商品マスタ基本属性部.規格漢字"
	xSql = xSql & "     , UM_K商品マスタ基本属性部.入数"
	xSql = xSql & "     , UM_K商品マスタ基本属性部.JIコード"
	xSql = xSql & "  FROM WM_DFS検索結果"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       UM_K商品マスタ基本属性部"
	xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = " & xstrShiiresakiCode
	xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = WM_DFS検索結果.グループコード"
	xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIコード"
	xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WM_DFS検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WM_DFS検索結果.表示順    =  " & xstrSeqNo
	Select Case cfMkArraySearchDataSecond(xSql, apShohinCnt, apShohinTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_reload_layer_toriatsukai_info.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Response.End
	End Select
	
	'--------------------------------------------------------
	' 会計情報を取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT UM_K会計単位マスタ.会計単位"
	xSql = xSql & "     , UM_K会計単位マスタ.会計単位名"
	xSql = xSql & "  FROM WM_DFS検索結果"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       UM_K商品マスタ会計単位別属性部"
	xSql = xSql & "    ON WM_DFS検索結果.JIコード = UM_K商品マスタ会計単位別属性部.JIコード"
	xSql = xSql & "   AND UM_K商品マスタ会計単位別属性部.仕入先CD = " & xstrShiiresakiCode
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       UM_K会計単位マスタ"
	xSql = xSql & "    ON UM_K商品マスタ会計単位別属性部.会計単位 = UM_K会計単位マスタ.会計単位"
	xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = '" & xstrSessionId & "'"
	xSql = xSql & "   AND WM_DFS検索結果.作成日時  = '" & xstrWorkDateTime & "'"
	xSql = xSql & "   AND WM_DFS検索結果.表示順    =  " & xstrSeqNo
	xSql = xSql & "   AND ISNULL(UM_K会計単位マスタ.予備エリア１,'') <> '" & P_CON_KOKUBU_GROUPTYPE_GROUPOUT & "'"	'国分ｸﾞﾙｰﾌﾟ外は除く
    xSql = xSql & "   AND UM_K商品マスタ会計単位別属性部.削除フラグ <> '2'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       UM_K会計単位マスタ.会計単位"
	Select Case cfMkArraySearchDataSecond(xSql, apKaikeiCnt, apKaikeiTbl, False)
		Case SQL_NG
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_reload_layer_toriatsukai_info.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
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
<div style="margin-top:10px;margin-left:30px;">
	KK商品コード：<%= apShohinTbl(0, 0)%><br>
	商品名：<%= apShohinTbl(1, 0)%><br>
	規格：<%= apShohinTbl(2, 0)%>　　　入数：<%= apShohinTbl(3, 0)%><br>
</div>
<%If apKaikeiCnt > 0 Then%>
<div style="margin-top:10px;margin-left:30px;">
	<table class="tbl_radius tbl_shadow tbl_border" width="200px;">
	<tr>
		<td class="cell_header cell_center">取扱会計単位</td>
	</tr>
	<%For xIdx = 0 To UBound(apKaikeiTbl, 2)%>
	<tr>
		<td class="cell_field">
			<span class="forLinkText" onclick="afPopupShohinInfo('<%= apShohinTbl(4, 0)%>', '<%= apKaikeiTbl(0, xIdx)%>');"><%= apKaikeiTbl(0, xIdx)%>:<%= apKaikeiTbl(1, xIdx)%></span>
		</td>
	</tr>
	<%Next%>
	</table>
</div>
<%End If%>
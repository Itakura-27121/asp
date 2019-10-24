<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff050/common_vbs.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*  ファイル名	: ajax_reload_layer_hanbai_jisseki_header.asp
'*  機能概要	: 販売実績レイヤー(ヘッダ部)の再読込み
'*  備考		:
'*  更新履歴	: Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 13.8.8  国分ｸﾞﾙｰﾌﾟ外表示対応 by tamura
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrShiiresakiCode
	Dim xstrInitKaikeiTanni
	
	'会計情報保持配列
	' 列0 : 会計単位
	' 列1 : 会計単位名
	Dim apKaikeiTbl()
	Dim apKaikeiCnt
	
On Error Resume Next
	
	'POSTされた値を取得
	xstrShiiresakiCode  = Trim(CStr(Request("hidShiiresakiCode")))
	xstrInitKaikeiTanni = Trim(CStr(Request("hidInitKaikeiTanni")))
	If xstrInitKaikeiTanni = "" Then
		xstrInitKaikeiTanni = "00"
	End If
	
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
	xSql = xSql & "SELECT 会計単位"
	xSql = xSql & "     , 会計単位名"
	xSql = xSql & "  FROM UM_K会計単位マスタ"
	xSql = xSql & " WHERE 仕入先CD = " & xstrShiiresakiCode

	If Session("KokubuGroupType") = P_CON_KOKUBU_GROUPTYPE_GROUPOUT Then
	'自会計分のみ
		xSql = xSql & " AND 会計単位 = '" & xstrInitKaikeiTanni & "'"
	Else
		xSql = xSql & " AND ISNULL(予備エリア１,'') <> '" & P_CON_KOKUBU_GROUPTYPE_GROUPOUT & "'"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       会計単位"
	Select Case cfMkArraySearchDataSecond(xSql, apKaikeiCnt, apKaikeiTbl, False)
		Case SQL_NG, SQL_DATA_NONE
			Call cfCloseDatabase
			Call csOutputLogTxt(err.number, "(ajax_reload_layer_hanbai_jisseki_header.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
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
<table width="600px" height="70px">
<colgroup>
	<col width="100px">
	<col width="200px">
	<col width="100px">
	<col width="200px">
</colgroup>
<tr style="height:30px;">
	<td style="text-align:right;">
		会計単位
	</td>
	<td>
		<select name="selHanbaiJisseki_KaikeiTanni" id="selHanbaiJisseki_KaikeiTanni" style="width:90%">
			<%For xIdx = 0 To UBound(apKaikeiTbl, 2)%>
			<option value="<%= apKaikeiTbl(0, xIdx)%>"  <%= cfCompareToSelected(apKaikeiTbl(0, xIdx), xstrInitKaikeiTanni)%>><%= apKaikeiTbl(0, xIdx)%>:<%= apKaikeiTbl(1, xIdx)%></option>
			<%Next%>
		</select>
	</td>
	<td style="text-align:right;">
		支社
	</td>
	<td>
		<select name="selHanbaiJisseki_Shisha" id="selHanbaiJisseki_Shisha" style="width:90%">
		</select>
	</td>
</tr>
<tr style="height:30px;">
	<td colspan="4" style="text-align:right;">
		<img src="<%= G_CON_IMG_BTN_SUB_REDISPLAY%>" alt="再表示" class="img_button" onclick="afAjax_ReloadHanbaiJissekiMeisaiLayer();">
	</td>
</tr>
</table>
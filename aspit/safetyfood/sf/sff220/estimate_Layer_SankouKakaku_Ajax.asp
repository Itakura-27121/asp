<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Layer_SankouKakaku_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff220/default_Common.asp"-->
<!--#INCLUDE FILE="../sff220/default_Control.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->

<%
'************************************************************************
'*	ファイル名		: estimate_Layer_SankouKakaku_Ajax.asp
'*	機能概要		: 見積入力：参考価格表示レイヤーAjax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■変数宣言
Dim apSankouKakakuDataTbl()		'検索結果参考価格情報リスト
Dim apSankouKakakuDataCnt		'検索結果参考価格情報件数
Dim apKaikeiTaniListCnt			'会計単位データ数
Dim apKaikeiTaniListTbl()		'会計単位データリスト
Dim apstrKaikeiTani				'会計単位
Dim apintRequestType			'要求タイプ(0:初回、1:再表示)

	Call asEstimateLayer_SankouKakakuAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Layer_SankouKakaku_Ajax.asp)")

Sub asEstimateLayer_SankouKakakuAjaxMain()
'************************************************************************
'*	関数名			: Sub asEstimateLayer_SankouKakakuAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asEstimateLayer_SankouKakakuAjaxMain(estimate_Layer_SankouKakaku_Ajax.asp)")
	'データ取得処理
	If afLoadSankouKakakuData() Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		'HTMLを作成
		If apintRequestType = 1 Then
			Call asCreateEstimateLayer_SankouKakakuDetail()
		Else
			Call asCreateEstimateLayer_SankouKakaku()
		End If
	Else
		If apintRequestType = 1 Then
			Response.Write "<div style=""margin-top: 10px;"">"
			Call asMake_MessageHtml_Height("参考価格情報の取得に失敗しました", "50px")
			Response.Write "</div>"
		Else
			Response.Write "<input type=""hidden"" id=""estimate_Layer_SankouKakaku_Ajax_Result"" value=""false"" />"
			Response.Write "<input type=""hidden"" id=""estimate_Layer_SankouKakaku_Ajax_Message"" value=""" & apstrMessage & """ />"
			Response.Write "<textarea id=""estimate_Layer_SankouKakaku_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
		End If
	End If
	
End Sub

Function afLoadSankouKakakuData()
'************************************************************************
'*	関数名			: Function afLoadSankouKakakuData
'*	機能概要		: 参考価格情報確認レイヤー用のデータ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrKKShohinCd			'KK商品コード
	
	afLoadSankouKakakuData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Exit Function
	End If
	
	'POSTされた値を取得
	xstrShiiresakiCd		 = Trim(CStr(Request("strShiiresakiCd")))
	xstrKKShohinCd			 = Trim(CStr(Request("strKKShohinCd")))
	apstrKaikeiTani			 = Trim(CStr(Request("strKaikeiTani")))
	apintRequestType		 = cfTryCInt(Trim(CStr(Request("intRequestType"))), 0)
	
	Call asOutputDebugModeLogMessage("afLoadSankouKakakuData(estimate_Layer_SankouKakaku_Ajax.asp)" & vbCrLf & _
									":nocache=" & Request("nocache") & vbCrLf & _
									":xstrShiiresakiCd=" & xstrShiiresakiCd & ",xstrKKShohinCd=" & xstrKKShohinCd & vbCrLf & _
									",apstrKaikeiTani=" & apstrKaikeiTani & ",apintRequestType=" & apintRequestType)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadSankouKakakuData(estimate_Layer_SankouKakaku_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'データ取得処理
	If Not(afGetSankouKakakuData(xstrShiiresakiCd, xstrKKShohinCd, apstrKaikeiTani, apSankouKakakuDataTbl, apSankouKakakuDataCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	'会計単位データリストの取得処理
	If apintRequestType = 0 Then
		If Not(afGetKaikeiTaniList(xstrShiiresakiCd, apKaikeiTaniListTbl, apKaikeiTaniListCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
	End If
	
	Call cfCloseDatabase
	
	afLoadSankouKakakuData = True
	
End Function

Sub asCreateEstimateLayer_SankouKakaku()
'************************************************************************
'*	関数名			: Sub asCreateEstimateLayer_SankouKakaku
'*	機能概要		: HTML出力処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xIdx
%>
<table style="margin-top: 10px;">
<tr>
	<td class="cell_left" style="padding-right: 10px;">
		会計単位
	</td>
	<td class="cell_left" width="200px" style="padding-right: 10px;">
		<select id="selSankouKakaku_KaikeiTani" name="selSankouKakaku_KaikeiTani">
			<%	Call csMakeTblList(apKaikeiTaniListTbl, apKaikeiTaniListCnt, 0, 1, apstrKaikeiTani) %>
		</select>
	</td>
	<td class="cell_left">
		<img src="<% = G_CON_IMG_BTN_SUB_REDISPLAY %>" name="imgRedisplay" class="img_button" alt="再表示"
		 onclick="asjRefleshSankouKakakuLayer();" />
	</td>
</tr>
</table>
<div id="idSankouKakakuLayerMeisai_Detail">
<%	Call asCreateEstimateLayer_SankouKakakuDetail() %>
</div>
<%'パラメータ%>
<input type="hidden" id="estimate_Layer_SankouKakaku_Ajax_Result" value="true" />
<%
End Sub

Sub asCreateEstimateLayer_SankouKakakuDetail()
'************************************************************************
'*	関数名			: Sub asCreateEstimateLayer_SankouKakakuDetail
'*	機能概要		: HTML出力処理(明細部)
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xIdx
	If apSankouKakakuDataCnt > 0 Then
%>
<table width="100%">
<tr>
	<td class="cell_right">
		直近の<% = apSankouKakakuDataCnt %>件表示
	</td>
</tr>
</table>
<table width="100%">
<colgroup>
	<col width="*">
	<col width="*">
	<col width="40px">
	<col width="85px">
	<col width="85px">
	<col width="100px">
	<col width="100px">
</colgroup>
<tr>
	<td class="cell_header cell_center" nowrap>得意先</td>
	<td class="cell_header cell_center" nowrap>仕入先</td>
	<td class="cell_header cell_center" nowrap>見積日</td>
	<td class="cell_header cell_center" nowrap>生販単価</td>
	<td class="cell_header cell_center" nowrap>納価</td>
	<td class="cell_header cell_center" nowrap>売上総利益</td>
	<td class="cell_header cell_center" nowrap>限界利益</td>
</tr>
<%		For xIdx = 0 To UBound(apSankouKakakuDataTbl, 2) %>
<tr>
	<td class="cell_field cell_left" style="word-break: break-all;">
		<% = apSankouKakakuDataTbl(0, xIdx) %>
	</td>
	<td class="cell_field cell_left" style="word-break: break-all;">
		<% = apSankouKakakuDataTbl(1, xIdx) %>
	</td>
	<td class="cell_field cell_center">
		<% = apSankouKakakuDataTbl(2, xIdx) %>
	</td>
	<td class="cell_field cell_right">
		<%
		If cfNullToDefault(apSankouKakakuDataTbl(3, xIdx), "") <> "" Then
			Response.Write FormatNumber(apSankouKakakuDataTbl(3, xIdx), 0, -1, 0, -1) & "円"
		End If
		%>
	</td>
	<td class="cell_field cell_right">
		<%
		If cfNullToDefault(apSankouKakakuDataTbl(4, xIdx), "") <> "" Then
			Response.Write FormatNumber(apSankouKakakuDataTbl(4, xIdx), 0, -1, 0, -1) & "円"
		End If
		%>
	</td>
	<td class="cell_field cell_right">
		<%
		If cfNullToDefault(apSankouKakakuDataTbl(5, xIdx), "") <> "" Then
			Response.Write FormatNumber(apSankouKakakuDataTbl(5, xIdx), 0, -1, 0, -1) & "円 "
		End If
		If cfNullToDefault(apSankouKakakuDataTbl(6, xIdx), "") <> "" Then
			Response.Write "（" & FormatNumber(apSankouKakakuDataTbl(6, xIdx), 0, -1, 0, -1) & "％）"
		End If
		%>
	</td>
	<td class="cell_field cell_right">
		<%
		If cfNullToDefault(apSankouKakakuDataTbl(7, xIdx), "") <> "" Then
			Response.Write FormatNumber(apSankouKakakuDataTbl(7, xIdx), 0, -1, 0, -1) & "円 "
		End If
		If cfNullToDefault(apSankouKakakuDataTbl(8, xIdx), "") <> "" Then
			Response.Write "（" & FormatNumber(apSankouKakakuDataTbl(8, xIdx), 0, -1, 0, -1) & "％）"
		End If
		%>
	</td>
</tr>
<%		Next %>
</table>
<%	Else %>
<div style="margin-top: 10px;">
<%		Call asMake_MessageHtml_Height("参考価格情報が存在しません", "50px") %>
</div>
<%	End If %>
<%
End Sub
%>

<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Layer_Tanto_Ajax.asp -->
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
'*	ファイル名		: estimate_Layer_Tanto_Ajax.asp
'*	機能概要		: 見積入力：担当者選択レイヤーAjax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
'■変数宣言
Dim apintMitsumoriSaki		'見積先
Dim apstrMitsumoriSakiCd	'得意先コード/量販店コード
Dim apstrMitsumoriSakiName	'得意先名/量販店名
Dim apDetailListTbl()		'検索結果担当者詳細情報リスト
Dim apDetailListCnt			'検索結果担当者詳細情報件数

	Call asEstimateLayer_TantoAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Layer_Tanto_Ajax.asp)")

Sub asEstimateLayer_TantoAjaxMain()
'************************************************************************
'*	関数名			: Sub asEstimateLayer_TantoAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asEstimateLayer_TantoAjaxMain(estimate_Layer_Tanto_Ajax.asp)")
	'データ取得処理
	If afLoadTantoData() Then
		'HTMLを作成
		Call asCreateEstimateLayer_Tanto()
	Else
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Tanto_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_Tanto_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_Tanto_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	End If
	
End Sub

Function afLoadTantoData()
'************************************************************************
'*	関数名			: Function afLoadTantoData
'*	機能概要		: 担当者選択レイヤー用のデータ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'************************************************************************
Dim objBASP
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrKaikeiTani			'会計単位
Dim xIdx
	
	afLoadTantoData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xstrShiiresakiCd		 = Trim(CStr(Request("strShiiresakiCd")))
	xstrKaikeiTani			 = Trim(CStr(Request("strKaikeiTani")))
	apintMitsumoriSaki		 = cfTryCInt(Trim(CStr(Request("intMitsumoriSaki"))), 0)
	apstrMitsumoriSakiCd	 = Trim(CStr(Request("strMitsumoriSakiCd")))
	apstrMitsumoriSakiName	 = objBASP.Base64(Trim(CStr(Request("strMitsumoriSakiName"))), 5)
	
	Set objBASP = Nothing
	
	Call asOutputDebugModeLogMessage("afLoadTantoData(estimate_Layer_Tanto_Ajax.asp)" & vbCrLf & _
									":nocache=" & Request("nocache") & vbCrLf & _
									":xstrShiiresakiCd=" & xstrShiiresakiCd & ",xstrKaikeiTani=" & xstrKaikeiTani & vbCrLf & _
									",apintMitsumoriSaki=" & apintMitsumoriSaki & ",apstrMitsumoriSakiCd=" & apstrMitsumoriSakiCd & ",apstrMitsumoriSakiName=" & apstrMitsumoriSakiName)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadTantoData(estimate_Layer_Tanto_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'データ取得処理
	If Not(afGetTantoDetailData(xstrShiiresakiCd, xstrKaikeiTani, apintMitsumoriSaki, apstrMitsumoriSakiCd, "", apDetailListTbl, apDetailListCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	
	Call cfCloseDatabase
	
	afLoadTantoData = True
	
End Function

Sub asCreateEstimateLayer_Tanto()
'************************************************************************
'*	関数名			: Sub asCreateEstimateLayer_Tanto
'*	機能概要		: HTML出力処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xIdx
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<table width="100%" style="margin-top: 10px;">
<tr>
	<td class="cell_left" width="50px">
		<% = cfIIf(apintMitsumoriSaki = 1, "得意先", "量販店") %>
	</td>
	<td class="cell_left">
	<%
		Response.Write apstrMitsumoriSakiCd & cfIIf(apstrMitsumoriSakiCd = "" And apstrMitsumoriSakiName = "", "", "：") & apstrMitsumoriSakiName
	%>
	</td>
	<td class="cell_right" width="100px">
		<% If apDetailListCnt > 0 Then %>
		直近の<% = apDetailListCnt %>件表示
		<% End If %>
	</td>
</tr>
</table>
<%	If apDetailListCnt > 0 Then %>
<table border=1 width="100%" style="margin-top: 10px;">
<colgroup>
	<col width="*">
	<col width="80px">
	<col width="70px">
</colgroup>
<tr>
	<td class="common_search_cell_header cell_center" nowrap>担当者名</td>
	<td class="common_search_cell_header cell_center" nowrap>最終見積日</td>
	<td class="common_search_cell_header cell_center" nowrap>見積件数</td>
</tr>
<%	For xIdx = 0 To apDetailListCnt - 1 %>
<tr>
 	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="asjSetTantoInfoValue('<% = apDetailListTbl(1 , xIdx) %>', '<% = apDetailListTbl(2 , xIdx) %>', '<% = apDetailListTbl(3 , xIdx) %>', '<% = apDetailListTbl(4 , xIdx) %>')"><% = apDetailListTbl(1 , xIdx) %></span>
	</td>
	<td class="common_search_cell_field cell_center">
		<% = apDetailListTbl(5 , xIdx) %>
	</td>
	<td class="common_search_cell_field cell_right">
		<% = apDetailListTbl(6 , xIdx) %>
	</td>
</tr>
<%	Next %>
</table>
<%	Else %>
<div style="margin-top: 10px;">
<%		Call asMake_MessageHtml_Height("選択可能な担当者は未登録です", "50px") %>
</div>
<%	End If %>
<%'パラメータ%>
<input type="hidden" id="estimate_Layer_Tanto_Ajax_Result" value="true" />
<%
End Sub
%>

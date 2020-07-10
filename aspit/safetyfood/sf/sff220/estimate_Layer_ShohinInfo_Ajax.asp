<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_Layer_ShohinInfo_Ajax.asp -->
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
'*	ファイル名		: estimate_Layer_ShohinInfo_Ajax.asp
'*	機能概要		: 見積入力：商品情報確認レイヤーAjax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
'■変数宣言
Dim apstrKKShohinCd			'KK商品コード
Dim apstrLayerShohinName	'商品名称
Dim apstrLayerKikaku		'規格
Dim apstrLayerIrisu			'入数
Dim apstrLayerMakerCd		'メーカーコード
Dim apstrLayerMakerNm		'メーカー名
Dim apstrLayerShiiresakiCd	'仕入先コード
Dim apstrLayerShiiresakiNm	'仕入先名
Dim apstrLayerTanka			'生販単価
Dim apShohinInfoDataTbl()	'検索結果商品情報リスト
Dim apShohinInfoDataCnt		'検索結果商品情報件数

	Call asEstimateLayer_ShohinInfoAjaxMain()
	Call asOutputDebugModeLogMessage("End(estimate_Layer_ShohinInfo_Ajax.asp)")

Sub asEstimateLayer_ShohinInfoAjaxMain()
'************************************************************************
'*	関数名			: Sub asEstimateLayer_ShohinInfoAjaxMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	Call asOutputDebugModeLogMessage("asEstimateLayer_ShohinInfoAjaxMain(estimate_Layer_ShohinInfo_Ajax.asp)")
	'データ取得処理
	If afLoadShohinInfoData() Then
		'HTMLを作成
		Call asCreateEstimateLayer_ShohinInfo()
	Else
		Response.Write "<input type=""hidden"" id=""estimate_Layer_ShohinInfo_Ajax_Result"" value=""false"" />"
		Response.Write "<input type=""hidden"" id=""estimate_Layer_ShohinInfo_Ajax_Message"" value=""" & apstrMessage & """ />"
		Response.Write "<textarea id=""estimate_Layer_ShohinInfo_Ajax_Detail"" class=""nodisp"">" & apstrDetail & "</textearea>"
	End If
	
End Sub

Function afLoadShohinInfoData()
'************************************************************************
'*	関数名			: Function afLoadShohinInfoData
'*	機能概要		: 商品情報確認レイヤー用のデータ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Dim objBASP
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrKaikeiTani			'会計単位
Dim xstrKijunDate
	
	afLoadShohinInfoData = False
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Exit Function
	End If
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xstrShiiresakiCd		 = Trim(CStr(Request("strShiiresakiCd")))
	xstrKaikeiTani			 = Trim(CStr(Request("strKaikeiTani")))
	apstrKKShohinCd			 = Trim(CStr(Request("strKKShohinCd")))
	xstrKijunDate			 = Trim(CStr(Request("strKijunDate")))
	apstrLayerShohinName	 = objBASP.Base64(Trim(CStr(Request("strLayerShohinName"))), 5)
	apstrLayerKikaku		 = objBASP.Base64(Trim(CStr(Request("strLayerKikaku"))), 5)
	apstrLayerIrisu			 = objBASP.Base64(Trim(CStr(Request("strLayerIrisu"))), 5)
	apstrLayerMakerCd		 = objBASP.Base64(Trim(CStr(Request("strLayerMakerCd"))), 5)
	apstrLayerMakerNm		 = objBASP.Base64(Trim(CStr(Request("strLayerMakerNm"))), 5)
	apstrLayerShiiresakiCd	 = objBASP.Base64(Trim(CStr(Request("strLayerShiiresakiCd"))), 5)
	apstrLayerShiiresakiNm	 = objBASP.Base64(Trim(CStr(Request("strLayerShiiresakiNm"))), 5)
	apstrLayerTanka			 = objBASP.Base64(Trim(CStr(Request("strLayerTanka"))), 5)
	
	Set objBASP = Nothing
	
	Call asOutputDebugModeLogMessage("afLoadShohinInfoData(estimate_Layer_ShohinInfo_Ajax.asp)" & vbCrLf & _
									":nocache=" & Request("nocache") & vbCrLf & _
									":xstrShiiresakiCd=" & xstrShiiresakiCd & ",xstrKaikeiTani=" & xstrKaikeiTani & _
									",apstrKKShohinCd=" & apstrKKShohinCd & ",xstrKijunDate=" & xstrKijunDate & vbCrLf & _
									",apstrLayerShohinName=" & apstrLayerShohinName & ",apstrLayerKikaku=" & apstrLayerKikaku & ",apstrLayerIrisu=" & apstrLayerIrisu & _
									",apstrLayerMakerCd=" & apstrLayerMakerCd & ",apstrLayerMakerNm=" & apstrLayerMakerNm & _
									",apstrLayerShiiresakiCd=" & apstrLayerShiiresakiCd & ",apstrLayerShiiresakiNm=" & apstrLayerShiiresakiNm & ",apstrLayerTanka=" & apstrLayerTanka)
	
	If Not(cfConnectDatabaseSecond) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "afLoadShohinInfoData(estimate_Layer_ShohinInfo_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'データ取得処理
	If Not(afGetShohinInfoData(xstrShiiresakiCd, xstrKaikeiTani, apstrKKShohinCd, xstrKijunDate, apShohinInfoDataTbl, apShohinInfoDataCnt)) Then
		Call cfCloseDatabase
		Exit Function
	End If
	If apShohinInfoDataCnt = 0 Then
		If afIsExistsShohinKihon(xstrShiiresakiCd, xstrKaikeiTani, apstrKKShohinCd) Then
			apstrDetail = "入力されたＫＫ商品コードは当該会計単位での取り扱いがありません"
		Else
			apstrDetail = "入力されたＫＫ商品コードのマスタ情報は存在しません"
		End If
	End If
	
	Call cfCloseDatabase
	
	afLoadShohinInfoData = True
	
End Function

Sub asCreateEstimateLayer_ShohinInfo()
'************************************************************************
'*	関数名			: Sub asCreateEstimateLayer_ShohinInfo
'*	機能概要		: HTML出力処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xButtonStyle(6)
Dim xTmpCd
Dim xTmpNm
Dim xTmpMaker
Dim xTmpShiiresaki
Dim xIdx
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If apShohinInfoDataCnt > 0 Then
		xButtonStyle(1) = cfIIf(apstrLayerShohinName = CStr(cfNullToDefault(apShohinInfoDataTbl(1, 0),"")), "img_button img_hidden", "img_button")
		xButtonStyle(2) = cfIIf(apstrLayerKikaku = CStr(cfNullToDefault(apShohinInfoDataTbl(2, 0),"")), "img_button img_hidden", "img_button")
		xButtonStyle(3) = cfIIf(apstrLayerIrisu = CStr(cfNullToDefault(apShohinInfoDataTbl(3, 0),"")), "img_button img_hidden", "img_button")
		xButtonStyle(4) = cfIIf(apstrLayerMakerCd = CStr(cfNullToDefault(apShohinInfoDataTbl(4, 0),"")) And apstrLayerMakerNm = CStr(cfNullToDefault(apShohinInfoDataTbl(5, 0),"")), "img_button img_hidden", "img_button")
		xButtonStyle(5) = cfIIf(apstrLayerShiiresakiCd = CStr(cfNullToDefault(apShohinInfoDataTbl(6, 0),"")) And apstrLayerShiiresakiNm = CStr(cfNullToDefault(apShohinInfoDataTbl(7, 0),"")), "img_button img_hidden", "img_button")
		xButtonStyle(6) = cfIIf(apstrLayerTanka = CStr(cfNullToDefault(apShohinInfoDataTbl(8, 0),"")), "img_button img_hidden", "img_button")
		xButtonStyle(0) = "img_button img_hidden"
		For xIdx = 1 To 6
			If xButtonStyle(xIdx) = "img_button" Then
				xButtonStyle(0) = "img_button"
				Exit For
			End If
		Next
%>
<div style="margin-top:15px;margin-bottom:3px;">
	KK商品コード：<% = apstrKKShohinCd %>
</div>
<table width="100%" height="80px;">
<colgroup>
	<col width="70px">
	<col width="200px">
	<col width="200px">
	<col width="104px">
</colgroup>
<tr>
	<td></td>
	<td class="cell_header cell_header3 cell_center" nowrap>
		見積情報
	</td>
	<td class="cell_header cell_header3 cell_center" nowrap>
		マスタ情報
	</td>
	<td class="cell_header cell_header3 cell_center" nowrap>
		<img src="<% = G_CON_IMG_BTN_SUB_HANEI_ALL %>" alt="全て反映" id="btntLayer_Hanei_0" class="<% = xButtonStyle(0) %>" onclick="asjSetShohinMasterValue(0);">
	</td>
</tr>
<tr>
	<td class="cell_header cell_header3 cell_left" nowrap>
		商品名称
	</td>
	<td class="cell_field cell_left">
		<span id="idLayer_ShohinInfo_ShohinName"><% = apstrLayerShohinName %></span>
	</td>
	<td class="cell_field cell_left">
		<% = apShohinInfoDataTbl(1, 0) %>
	</td>
	<td class="cell_field cell_center">
		<img src="<% = G_CON_IMG_BTN_SUB_HANEI %>" alt="反映" id="btntLayer_Hanei_1" class="<% = xButtonStyle(1) %>" onclick="asjSetShohinMasterValue(1);">
		<input type="hidden" id="txtLayer_ShohinInfo_ShohinName" value="<% = apShohinInfoDataTbl(1, 0) %>" />
	</td>
</tr>
<tr>
	<td class="cell_header cell_header3 cell_left" nowrap>
		規格
	</td>
	<td class="cell_field cell_left">
		<span id="idLayer_ShohinInfo_Kikaku"><% = apstrLayerKikaku %></span>
	</td>
	<td class="cell_field cell_left">
		<% = apShohinInfoDataTbl(2, 0) %>
	</td>
	<td class="cell_field cell_center">
		<img src="<% = G_CON_IMG_BTN_SUB_HANEI %>" alt="反映" id="btntLayer_Hanei_2" class="<% = xButtonStyle(2) %>" onclick="asjSetShohinMasterValue(2);">
		<input type="hidden" id="txtLayer_ShohinInfo_Kikaku" value="<% = apShohinInfoDataTbl(2, 0) %>" />
	</td>
</tr>
<tr>
	<td class="cell_header cell_header3 cell_left" nowrap>
		入数
	</td>
	<td class="cell_field cell_left">
		<span id="idLayer_ShohinInfo_Irisu"><% = apstrLayerIrisu %></span>
	</td>
	<td class="cell_field cell_left">
		<% = apShohinInfoDataTbl(3, 0) %>
	</td>
	<td class="cell_field cell_center">
		<img src="<% = G_CON_IMG_BTN_SUB_HANEI %>" alt="反映" id="btntLayer_Hanei_3" class="<% = xButtonStyle(3) %>" onclick="asjSetShohinMasterValue(3);">
		<input type="hidden" id="txtLayer_ShohinInfo_Irisu" value="<% = apShohinInfoDataTbl(3, 0) %>" />
	</td>
</tr>
<tr>
	<td class="cell_header cell_header3 cell_left" nowrap>
		メーカー
	</td>
	<td class="cell_field cell_left">
		<span id="idLayer_ShohinInfo_Maker">
			<%
				Response.Write apstrLayerMakerCd & cfIIf(apstrLayerMakerCd = "" And apstrLayerMakerNm = "", "", "：") & apstrLayerMakerNm
			%>
		</span>
	</td>
	<td class="cell_field cell_left	">
		<%
			xTmpCd = cfNullToDefault(apShohinInfoDataTbl(4, 0), "")
			xTmpNm = cfNullToDefault(apShohinInfoDataTbl(5, 0), "")
			xTmpMaker = xTmpCd & cfIIf(xTmpCd = "" And xTmpNm = "", "", "：") & xTmpNm
			Response.Write xTmpMaker
		%>
	</td>
	<td class="cell_field cell_center">
		<img src="<% = G_CON_IMG_BTN_SUB_HANEI %>" alt="反映" id="btntLayer_Hanei_4" class="<% = xButtonStyle(4) %>" onclick="asjSetShohinMasterValue(4);">
		<input type="hidden" id="txtLayer_ShohinInfo_MakerCd" value="<% = apShohinInfoDataTbl(4, 0) %>" />
		<input type="hidden" id="txtLayer_ShohinInfo_MakerNm" value="<% = apShohinInfoDataTbl(5, 0) %>" />
	</td>
</tr>
<tr>
	<td class="cell_header cell_header3 cell_left" nowrap>
		仕入先
	</td>
	<td class="cell_field cell_left">
		<span id="idLayer_ShohinInfo_Shiiresaki">
			<%
				Response.Write apstrLayerShiiresakiCd & cfIIf(apstrLayerShiiresakiCd = "" And apstrLayerShiiresakiNm = "", "", "：") & apstrLayerShiiresakiNm
			%>
		</span>
	</td>
	<td class="cell_field cell_left">
		<%
			xTmpCd = cfNullToDefault(apShohinInfoDataTbl(6, 0), "")
			xTmpNm = cfNullToDefault(apShohinInfoDataTbl(7, 0), "")
			xTmpShiiresaki = xTmpCd & cfIIf(xTmpCd = "" And xTmpNm = "", "", "：") & xTmpNm
			Response.Write xTmpShiiresaki
		%>
	</td>
	<td class="cell_field cell_center">
		<img src="<% = G_CON_IMG_BTN_SUB_HANEI %>" alt="反映" id="btntLayer_Hanei_5" class="<% = xButtonStyle(5) %>" onclick="asjSetShohinMasterValue(5);">
		<input type="hidden" id="txtLayer_ShohinInfo_ShiiresakiCd" value="<% = apShohinInfoDataTbl(6, 0) %>" />
		<input type="hidden" id="txtLayer_ShohinInfo_ShiiresakiNm" value="<% = apShohinInfoDataTbl(7, 0) %>" />
	</td>
</tr>
<tr>
	<td class="cell_header cell_header3 cell_left" nowrap>
		生販単価
	</td>
	<td class="cell_field cell_left">
		<span id="idLayer_ShohinInfo_Tanka"><% = apstrLayerTanka %></span>
	</td>
	<td class="cell_field cell_left">
		<% = apShohinInfoDataTbl(8, 0) %>
	</td>
	<td class="cell_field cell_center">
		<img src="<% = G_CON_IMG_BTN_SUB_HANEI %>" alt="反映" id="btntLayer_Hanei_6" class="<% = xButtonStyle(6) %>" onclick="asjSetShohinMasterValue(6);">
		<input type="hidden" id="txtLayer_ShohinInfo_Tanka" value="<% = apShohinInfoDataTbl(8, 0) %>" />
	</td>
</tr>
</table>
<%		If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
<div class="forLinkText right" style="margin-top: 3px; margin-right: -15px;" onclick="asjOpenPopupShohinInfoPrintWindow()">
	印刷用ウィンドウを開く
	<form name="frmShohinInfoPrintWindow" action="../../../safetyfood/sf/sff220/estimate_Window_ShohinInfoPrint.asp" method="POST" target="sff220ShohinInfoPrintWindow">
		<input type="hidden" name="hidKKShohinCd" value="<% = apstrKKShohinCd %>">
		<input type="hidden" name="hidShohinName" value="<% = apstrLayerShohinName %>">
		<input type="hidden" name="hidKikaku" value="<% = apstrLayerKikaku %>">
		<input type="hidden" name="hidIrisu" value="<% = apstrLayerIrisu %>">
		<input type="hidden" name="hidMaker" value="<% = apstrLayerMakerCd & cfIIf(apstrLayerMakerCd = "" And apstrLayerMakerNm = "", "", "：") & apstrLayerMakerNm %>">
		<input type="hidden" name="hidShiiresaki" value="<% = apstrLayerShiiresakiCd & cfIIf(apstrLayerShiiresakiCd = "" And apstrLayerShiiresakiNm = "", "", "：") & apstrLayerShiiresakiNm %>">
		<input type="hidden" name="hidTanka" value="<% = apstrLayerTanka %>">
		<input type="hidden" name="hidMasterShohinName" value="<% = apShohinInfoDataTbl(1, 0) %>">
		<input type="hidden" name="hidMasterKikaku" value="<% = apShohinInfoDataTbl(2, 0) %>">
		<input type="hidden" name="hidMasterIrisu" value="<% = apShohinInfoDataTbl(3, 0) %>">
		<input type="hidden" name="hidMasterMaker" value="<% = xTmpMaker %>">
		<input type="hidden" name="hidMasterShiiresaki" value="<% = xTmpShiiresaki %>">
		<input type="hidden" name="hidMasterTanka" value="<% = apShohinInfoDataTbl(8, 0) %>">
	</form>
</div>
<br>
<%		End If %>
<%	Else %>
<div style="margin-top: 10px;">
<%		Call asMake_MessageHtml_Height(apstrDetail, "50px") %>
</div>
<%	End If %>
<%'パラメータ%>
<input type="hidden" id="estimate_Layer_ShohinInfo_Ajax_Result" value="true" />
<input type="hidden" id="estimate_Layer_ShohinInfo_Ajax_Valid" value="<% = cfIIf(apShohinInfoDataCnt = 0, "false", "true") %>" />
<%
End Sub
%>

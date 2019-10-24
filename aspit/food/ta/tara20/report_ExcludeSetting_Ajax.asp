<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_ExcludeSetting_Ajax.asp -->
<%
Response.Charset = "Shift_JIS"
SESSION("PROCID") = Request("strSessionProcID")
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Common.asp"-->
<!--#INCLUDE FILE="../tara20/default_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: report_ExcludeSetting_Ajax.asp
'*	機能概要		: 売上詳細分析：売上除外日選択画面ASP
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
Dim apstrTouGatsudo		'対象月度
Dim apstrZenGatsudo		'前年月度
Dim apintUriage			'表示条件（0:総売上(税込)、1:総売上(税抜)、2:純売上(税込)、3:純売上(税抜)）
Dim apstrTenpo			'店舗INDEXリスト
Dim apstrExWkCreateDate	'対象日ワーク作成日付
Dim apZennenCnt
Dim apZennenTbl()
Dim apTounenCnt
Dim apTounenTbl()

	Call asMain()

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xKigyoInfoCnt
Dim xKigyoInfoTbl()
Dim xintKessanDay
Dim xintGatsudoFlg
Dim xlngKigyoCd
Dim xstrZennenF
Dim xstrZennenT
Dim xstrTounenF
Dim xstrTounenT
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'パラメータ取得
	apstrTouGatsudo		 = Trim(CStr(Request("strTouGatsudo")))
	apstrZenGatsudo		 = Trim(CStr(Request("strZenGatsudo")))
	apintUriage			 = cfTryCInt(Request("intUriage"), 2)
	apstrTenpo			 = Trim(CStr(Request("strTenpo")))
	apstrExWkCreateDate = apstrCreateDate
	If apblnIsTenpo Then
		apstrTenpo = "0"
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asMain(report_ExcludeSetting_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Call asResponseResultError()
		Exit Sub
	End If
	
	'企業マスタの情報を取得
	If Not(afGetKessanDayGatsudoFlg(apstrTenpo, xKigyoInfoTbl, xKigyoInfoCnt)) Then
		Call asResponseResultError()
		Exit Sub
	End If
	
	If xKigyoInfoCnt > 1 Then
		apstrMessage = "対象の店舗で月度の期間が異なるため、売上除外日選択はできません。"
		apstrDetail = "asMain(report_ExcludeSetting_Ajax.asp):月度期間違い:KigyoInfoCnt=" & xKigyoInfoCnt
		Call asErrorLogTxt(apstrDetail)
		Call asResponseResultError()
		Exit Sub
	End If
	xintKessanDay = CInt(xKigyoInfoTbl(0,0))
	xintGatsudoFlg = CInt(xKigyoInfoTbl(1,0))
	xlngKigyoCd = 0
	
	Call csGetGetudoDate(apstrZenGatsudo, xintKessanDay, xintGatsudoFlg, xstrZennenF, xstrZennenT)
	Call csGetGetudoDate(apstrTouGatsudo, xintKessanDay, xintGatsudoFlg, xstrTounenF, xstrTounenT)
	
	'前年の情報を取得(INSERT後SELECT)
	If Not(afGetDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 0, xstrZennenF, xstrZennenT, apintUriage, apstrTenpo, apZennenTbl, apZennenCnt)) Then
		Call asResponseResultError()
		Exit Sub
	End If
	
	'当年の情報を取得(INSERT後SELECT)
	If Not(afGetDayInfoTbl(apstrExWkCreateDate, xlngKigyoCd, 1, xstrTounenF, xstrTounenT, apintUriage, apstrTenpo, apTounenTbl, apTounenCnt)) Then
		Call asResponseResultError()
		Exit Sub
	End If
	
	'終了処理
	Call cfCloseDatabase
	Call asResponseResult()
	
End Sub

Sub asResponseResult()
'************************************************************************
'*	関数名			: Sub asResponseResult
'*	機能概要		: 終了処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xUriageMessage
Dim xIdx
	Select Case apintUriage
	Case 0
		xUriageMessage = "売上金額は「総売上（税込）」表示です。"
	Case 1
		xUriageMessage = "売上金額は「総売上（税抜）」表示です。"
	Case 2
		xUriageMessage = "売上金額は「純売上（税込）」表示です。"
	Case 3
		xUriageMessage = "売上金額は「純売上（税抜）」表示です。"
	End Select
%>
<div style="width: 575px; height: auto; margin-bottom: 10px; border: 2px solid pink; padding: 5px; ">
	<div class="common_search_div_title" style="margin-top: 0px;">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">売上除外日選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button" style="float:right;" alt="閉じる"
		 onclick="$('#divExcludeSetting').hide()" />
		<div style="clear:both;">
		</div>
	</div>
	<div>
		<div style="margin: 10px;">
			売上から除外する日のチェックボックスを外してください。
		</div>
		<div>
			複数店舗を選択した場合、天候は「空白」、売上金額は選択店舗の合計金額となります。
			<br />
			<% = xUriageMessage %>
		</div>
		<div class="clearfix">
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="リセット" class="img_right img_button"
			 onclick="asjResetExcludeSetting();" />
		</div>
		<table width="100%" style="margin-top: 5px;">
		<tr>
			<td style="width: 290px; vertical-align:top; padding: 5px;">
				<table class="tbl_radius tbl_shadow tbl_border">
				<colgroup>
					<col width="40px" />
					<col width="20px" />
					<col width="50px" />
					<col width="70px" />
					<col width="20px" />
				</colgroup>
				<tr>
					<td class="common_search_cell_header cell_center" nowrap colspan="5">
						<% = Left(apstrZenGatsudo, 4) %>年<% = CInt(Right(apstrZenGatsudo, 2)) %>月度
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap colspan="5">
						平日：<label id="lblZennenDayCount-a0">0</label>日　　
						土：<label id="lblZennenDayCount-a1">0</label>日　　
						日祝：<label id="lblZennenDayCount-a2">0</label>日
					</td>
				</tr>
				<%	For xIdx = 0 To UBound(apZennenTbl, 2) %>
				<tr>
					<td class="cell_field cell_center" nowrap>
						<span class="<% = apZennenTbl(3, xIdx) %>"><% = Right(apZennenTbl(0, xIdx), 5) %></span>
					</td>
					<td class="cell_field cell_center">
						<span class="<% = apZennenTbl(3, xIdx) %>"><% = Right(apZennenTbl(2, xIdx), 5) %></span>
					</td>
					<td class="cell_field cell_center" nowrap>
						<% = apZennenTbl(4, xIdx) %>
					</td>
					<td class="cell_field cell_right" nowrap>
						<% = afFormatUriageKingaku(apZennenTbl(5, xIdx)) %>
					</td>
					<td class="cell_field cell_center">
						<input type="checkbox" name="'<% = apZennenTbl(0, xIdx) %>'" value="<% = apZennenTbl(5, xIdx) %>"
						 class="chkZennenDayEnable chkZennenDayType<% = apZennenTbl(1, xIdx) %>" onclick="asjCaluculateExcludeSetting();" checked />
					</td>
				</tr>
				<%	Next %>
				<tr>
					<td class="cell_header cell_center" colspan="3">合計</td>
					<td class="cell_header cell_right" colspan="2">
						<label id="lblZennenKingaku">0</label>
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap colspan="5">
						平日：<label id="lblZennenDayCount-b0">0</label>日　　
						土：<label id="lblZennenDayCount-b1">0</label>日　　
						日祝：<label id="lblZennenDayCount-b2">0</label>日
					</td>
				</tr>
				</table>
			</td>
			<td style="width: 280px; vertical-align:top; padding: 5px;">
				<table class="tbl_radius tbl_shadow tbl_border">
				<colgroup>
					<col width="40px" />
					<col width="20px" />
					<col width="50px" />
					<col width="70px" />
					<col width="20px" />
				</colgroup>
				<tr>
					<td class="common_search_cell_header cell_center" nowrap colspan="5">
						<% = Left(apstrTouGatsudo, 4) %>年<% = CInt(Right(apstrTouGatsudo, 2)) %>月度
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap colspan="5">
						平日：<label id="lblTounenDayCount-a0">0</label>日　　
						土：<label id="lblTounenDayCount-a1">0</label>日　　
						日祝：<label id="lblTounenDayCount-a2">0</label>日
					</td>
				</tr>
				<%	For xIdx = 0 To UBound(apTounenTbl, 2) %>
				<tr>
					<td class="cell_field cell_center" nowrap>
						<span class="<% = apTounenTbl(3, xIdx) %>"><% = Right(apTounenTbl(0, xIdx), 5) %></span>
					</td>
					<td class="cell_field cell_center">
						<span class="<% = apTounenTbl(3, xIdx) %>"><% = Right(apTounenTbl(2, xIdx), 5) %></span>
					</td>
					<td class="cell_field cell_center" nowrap>
						<% = apTounenTbl(4, xIdx) %>
					</td>
					<td class="cell_field cell_right" nowrap>
						<% = afFormatUriageKingaku(apTounenTbl(5, xIdx)) %>
					</td>
					<td class="cell_field cell_center">
						<input type="checkbox" name="'<% = apTounenTbl(0, xIdx) %>'" value="<% = apTounenTbl(5, xIdx) %>"
						 class="chkTounenDayEnable chkTounenDayType<% = apTounenTbl(1, xIdx) %>" onclick="asjCaluculateExcludeSetting();" checked />
					</td>
				</tr>
				<%	Next %>
				<tr>
					<td class="cell_header cell_center" colspan="3">合計</td>
					<td class="cell_header cell_right" colspan="2">
						<label id="lblTounenKingaku">0</label>
					</td>
				</tr>
				<tr>
					<td class="cell_header cell_center" nowrap colspan="5">
						平日：<label id="lblTounenDayCount-b0">0</label>日　　
						土：<label id="lblTounenDayCount-b1">0</label>日　　
						日祝：<label id="lblTounenDayCount-b2">0</label>日
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	<input type="hidden" id="hidExcludeSettingAjax_Result" value="0" />
	<input type="hidden" id="hidZennenDayCount0" value="0" />
	<input type="hidden" id="hidZennenDayCount1" value="0" />
	<input type="hidden" id="hidZennenDayCount2" value="0" />
	<input type="hidden" id="hidZennenKingaku" value="0" />
	<input type="hidden" id="hidTounenDayCount0" value="0" />
	<input type="hidden" id="hidTounenDayCount1" value="0" />
	<input type="hidden" id="hidTounenDayCount2" value="0" />
	<input type="hidden" id="hidTounenKingaku" value="0" />
	<input type="hidden" id="hidExWkCreateDate" value="<% = apstrExWkCreateDate %>" />
</div>
<%
End Sub

Sub asResponseResultError()
'************************************************************************
'*	関数名			: Sub asResponseResultError
'*	機能概要		: 異常終了処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
%>
<div style="width: 600px;">
<%
	Call asMake_MessageHtml_Height(apstrMessage, "50px")
%>
	<input type="hidden" id="hidExcludeSettingAjax_Result" value="1" />
</div>
<%
End Sub
%>

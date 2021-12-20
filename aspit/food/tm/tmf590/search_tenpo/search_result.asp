<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../common/format.asp"-->
<!--#INCLUDE FILE="../0common_vbscript.asp"-->
<!--#INCLUDE FILE="search_sql.asp"-->
<%
'************************************************************************
'*  ファイル名  : search_result.asp
'*  機能概要    : 検索結果画面を作成
'*  備考        :
'*  更新履歴    : 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*              : 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*              : Rev 11.12.14 閉店店舗対応処理変更 by 高木
'*              : Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*              : Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim apSearchTenpo_Result
	

	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'店舗一覧取得
	apSearchTenpo_Result = afSearchTenpo_GetTenpoList()
	Select Case apSearchTenpo_Result
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		Call asSearchTenpo_MeisaiHtml()
    Case SQL_DATA_NONE
		Call asSearchTenpo_MessageHtml("検索データはありませんでした")
    Case SQL_DATA_DEL
		Call asSearchTenpo_MessageHtml("ユーザによりデータが削除されています<br>検索をやり直してください")
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(apSearchTenpo_Result) Then
		    Call asSearchTenpo_MessageHtml(MSG_ERR001)
        Else
		    Call asSearchTenpo_MessageHtml(MSG_ERR057)
        End If
    End Select

    If apSearchTenpo_Houkou = 0 Then 
        Call csCollectOperationLog("店舗検索実行")
    End If

Sub asSearchTenpo_MeisaiHtml()
'************************************************************************
'*  関数名      : Sub asSearchTenpo_MeisaiHtml 
'*  機能概要    : 検索結果明細HTMLを出力
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'*              : Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
Dim xKeyCd1		'キー１（企業）
Dim xKeyCd2		'キー２（業態または地区）
Dim xTenpoCd	'店舗CD
Dim xName		'名称
Dim xConfig		'設定有無
Dim xBreakCd	'ブレークCD
Dim xBreakNm	'ブレーク名称
Dim xNameContent	'名称部分のHTML
Dim xConfigContent	'設定有無のHTML
Dim xIdx
Dim xBreakBefore
Dim xTenpoNone
	xTenpoNone = True
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
	
	' 現在ページ
	xPage = apSearchTenpo_RcdNumber/CLng(apSearchTenpo_DispMaxCnt)+1
	' 総ページ数
	xPageMax = (apSearchTenpo_TenpoCnt + CLng(apSearchTenpo_DispMaxCnt) - 1) \ CLng(apSearchTenpo_DispMaxCnt)
	If apSearchTenpo_Result = BUTTON_BACK Or apSearchTenpo_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchTenpo_Result = BUTTON_NEXT Or apSearchTenpo_Result = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divSearchResult">
	<%'ナビゲーション %>
	<table width="620px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="common_search_cell_header" valign="middle">
			<table width="100%">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="140px" class="common_search_cell_title">
					検　索　結　果
					<input type="hidden" id="hidSearchTenpo_DispMaxCnt" value="<% = apSearchTenpo_DispMaxCnt %>" />
					<input type="hidden" id="hidSearchTenpo_RcdNumber" value="<% = apSearchTenpo_RcdNumber %>" />
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchTenpoPrev" alt="前のデータ" class="img_button"
					 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
				</td>
				<td class="common_search_cell_title">
					件数：<strong><% = apSearchTenpo_TenpoCnt %></strong>件（
					<select size="1" id="selSearchTenpoPage" onchange="asjMovePage(this.value)" style="width: 45px">
						<%	For xIdx = 1 To xPageMax %>
						<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
					</select>
					 / <% = xPageMax %>）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchTenpoNext" alt="次のデータ" class="img_button"
					 onclick="asjMoveNextPage();" style="visibility:<% = xVisibleBtnNext %>;" />
				</td>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<%'明細 %>
	<table width="620px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">

	<tr>
		<td width="60px" class="common_search_cell_header cell_center">設定</td>
		<td width="48px" class="common_search_cell_header cell_center">店舗CD</td>
		<td class="common_search_cell_header cell_center">店　舗　名</td>
	</tr>
	</table>
<%
	If apSearchTenpo_TenpoCnt > 0 Then
		For xIdx = 0 To UBound(apSearchTenpo_TenpoTbl, 2)
			If CLng(apSearchTenpo_TenpoTbl(2, xIdx)) <> 0 Then
				xTenpoNone = False
				Exit For
			End If
		Next
%>
	<div style="width: 620px; height:216px; overflow:auto; padding:0px; margin-left:12px; text-align:left;">
		<table width="620px" class="tbl_radius tbl_shadow tbl_border" style="margin:0px">

<%
		xBreakBefore = 0
		For xIdx = 0 To UBound(apSearchTenpo_TenpoTbl, 2)
			xKeyCd1  = CLng(apSearchTenpo_TenpoTbl(0, xIdx))
			xKeyCd2  = CLng(apSearchTenpo_TenpoTbl(1, xIdx))
			xTenpoCd = CLng(apSearchTenpo_TenpoTbl(2, xIdx))
			xName    = CStr(apSearchTenpo_TenpoTbl(3, xIdx))
			xConfig  = CStr(apSearchTenpo_TenpoTbl(4, xIdx))
			xBreakCd = CLng(apSearchTenpo_TenpoTbl(5, xIdx))
			xBreakNm = CStr(apSearchTenpo_TenpoTbl(6, xIdx))
			
			xNameContent = "<a href=""javascript:asjChoiceTenpo(" & xKeyCd1 & ", " & xKeyCd2 & "," & xTenpoCd & ", '" & xName & "');"">" & xName & "</a>"
			xConfigContent = cfSetSpace(xConfig)
			
			If xKeyCd2 = 0 And xTenpoCd = 0 Then
				'○企業基本設定
%>
		<%	If xTenpoNone Then %>
		<tr>
			<td class="common_search_cell_header sub_cell_header2 cell_center"><% = xConfigContent %></td>
			<td class="common_search_cell_header sub_cell_header2 cell_left"><% = xNameContent %></td>
		</tr>
		<%	Else %>
		<tr>
			<td class="common_search_cell_header sub_cell_header2 cell_center"><% = xConfigContent %></td>
			<td class="common_search_cell_header sub_cell_header2 cell_left" colspan="2"><% = xNameContent %></td>
		</tr>
		<%	End If %>
<%
			ElseIf xKeyCd2 <> 0 And xTenpoCd = 0 Then
				'○業態または地区
%>
		<%	If xTenpoNone Then %>
		<tr>
			<td class="common_search_cell_header sub_cell_header3 cell_center"><% = xConfigContent %></td>
			<td class="common_search_cell_header sub_cell_header3 cell_left"><% = xNameContent %></td>
		</tr>
		<%	Else %>
		<tr>
			<td class="common_search_cell_header sub_cell_header3 cell_center"><% = xConfigContent %></td>
			<td class="common_search_cell_header sub_cell_header3 cell_left" colspan="2"><% = xNameContent %></td>
		</tr>
		<%	End If %>
<%
			ElseIf xTenpoCd <> 0 Then
				'○店舗
				If xBreakBefore <> xBreakCd Then
					xBreakBefore = xBreakCd
					'○ブレークキー割り込み(業態または地区)
%>
		<tr>
			<td class="common_search_cell_field sub_cell_header3 cell_center">　</td>
			<td class="common_search_cell_field sub_cell_header3 cell_left" colspan="2"><% = xBreakNm %></td>
		</tr>
<%
				End If
%>
		<tr>
			<td width="60px" class="common_search_cell_field cell_center"><% = xConfigContent %></td>
			<td width="48px" class="common_search_cell_field cell_right"><% = xTenpoCd %></td>
			<td class="common_search_cell_field cell_left"><% = xNameContent %></td>
		</tr>
<%
			End If
		Next
%>
		</table>
	</div>
<%
	End If
%>
</div>
<%
End Sub


Sub asSearchTenpo_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchTenpo_MessageHtml
'*	版数			: 001
'*	機能概要		: 検索結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="200px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>

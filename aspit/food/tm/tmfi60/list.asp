<!-- list.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*  モジュール名	: list.asp
'*  機能概要		: 検索結果画面を作成
'*  備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************

    '結果HTML出力前処理(**これがないとAjaxでロード時、文字化けします)
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	Call asSearchMaster_MeisaiHtml()
%>

<%	
Sub asSearchMaster_MeisaiHtml()
'************************************************************************
'*	関数名			: Sub asSearchMaster_MeisaiHtml 
'*	機能概要		: 検索結果明細HTMLを出力
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xKigyoCd            '企業CD
Dim xBumonCd	    	'部門CD
Dim xBumonNm		    '部門名称
Dim xMasterCd	    	'納品先CD
Dim xMasterNm		    '納品先名称
Dim xCenterFee		    'ｾﾝﾀｰﾌｨｰ
Dim xCodeContent	    '納品先CD部分のHTML
Dim xNameContent	    '納品先名称のHTML
Dim xTenpoCd            '店舗CD
Dim xTenpoNm            '店舗名称
Dim xTenpoCdPrev		'前レコードの店舗CD
Dim xIdx
	
	' 現在ページ
	xPage = apSearchMaster_RcdNumber/CInt(apSearchMaster_DispMaxCnt)+1
	' 総ページ数
	xPageMax = (apSearchMasterCnt + CInt(apSearchMaster_DispMaxCnt) - 1) \ CInt(apSearchMaster_DispMaxCnt)
	
	If apSearchMaster_Result = BUTTON_BACK Or apSearchMaster_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchMaster_Result = BUTTON_NEXT Or apSearchMaster_Result = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
<div id="divSearchResult">
	<%'ナビゲーション %>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="sub_cell_header" valign="middle">
			<table width="100%" style="color: white">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="100px" class="common_search_cell_title">
					検　索　結　果
					<input type="hidden" id="hidSearchMaster_DispMaxCnt" value="<% = apSearchMaster_DispMaxCnt %>" />
					<input type="hidden" id="hidSearchMaster_RcdNumber" value="<% = apSearchMaster_RcdNumber %>" />
				</td>
				<td width="10px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgSearchMasterPrev" alt="前のデータ" class="img_button"
					 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
				</td>
				<td class="common_search_cell_title">
					件数   <strong><% = apSearchMasterCnt %></strong>件（
					<select size="1" id="selSearchMasterPage" onchange="asjMovePage(this.value)" style="width: 45px">
						<%	For xIdx = 1 To xPageMax %>
						<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
						<%	Next %>
					</select>
					 / <% = xPageMax %>頁 ）
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchMasterNext" alt="次のデータ" class="img_button"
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
<%
	Select Case apSearchMaster_DispType  
	Case P_CON_DISP_T_BUMON
%>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="50px" />
		<col width="180px" />
		<col width="80px" />
		<col />
		<col width="50px" />
	</colgroup>
	<tr>
		<td class="sub_cell_header cell_center">部門CD</td>
		<td class="sub_cell_header cell_center">部門名称</td>
		<td class="sub_cell_header cell_center">納品先CD</td>
		<td class="sub_cell_header cell_center">納品先名称</td>
		<td class="sub_cell_header cell_center">ｾﾝﾀｰﾌｨｰ</td>
	</tr>
	</table>
<%
	If apSearchMasterCnt > 0 Then
%>
	<div style="width: 597px; height:345px; overflow:auto; padding:0; margin-left:10px; text-align:left;">
		<table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0">
		<colgroup>
			<col width="50px" />
			<col width="180px" />
			<col width="80px" />
			<col />
			<col width="50px" />
		</colgroup>
<%
		xTenpoCdPrev = ""
		
		For xIdx = 0 To UBound(apSearchMasterTbl, 2)
		    xKigyoCd = CLng(apSearchMasterTbl(0, xIdx))
		    xTenpoCd = CInt(apSearchMasterTbl(1, xIdx))
		    xTenpoNm = CStr(apSearchMasterTbl(2, xIdx))
			xBumonCd = CInt(apSearchMasterTbl(3, xIdx))
			xBumonNm = CStr(apSearchMasterTbl(4, xIdx))
			xMasterCd = CStr(apSearchMasterTbl(5, xIdx))
			xMasterNm = CStr(apSearchMasterTbl(6, xIdx))
			Select Case CStr(apSearchMasterTbl(7, xIdx))  
			Case ""
				xCenterFee = ""
			Case "1"
				xCenterFee = "対象"
			Case "0"
				xCenterFee = "対象外" 
			End Select				
				
			xCodeContent = "<a href=""javascript:asjChoiceTBumonNohin(" & xKigyoCd & ", " & xTenpoCd & ", " & xBumonCd & ", '"  & xMasterCd & "', " & apSearchMaster_DispType & ");"">" & xBumonCd & "</a>"
			xNameContent = "<a href=""javascript:asjChoiceTBumonNohin(" & xKigyoCd & ", " & xTenpoCd & ", " & xBumonCd & ", '"  & xMasterCd & "', " & apSearchMaster_DispType & ");"">" & xBumonNm & "</a>"			
%>
<%
			If xTenpoCdPrev <> xTenpoCd Then
				xTenpoCdPrev = xTenpoCd
%>
		<tr>
			<td class="sub_cell_header sub_cell_header3" colspan="5"><% = xTenpoNm %></td>
		</tr>
<%
			End If
%>
		<tr>
			<td class="sub_cell_field cell_right"><% = xCodeContent %></td>
			<td class="sub_cell_field"><% = xNameContent %></td>
			<td class="sub_cell_field"><% = xMasterCd %></td>
			<td class="sub_cell_field"><% = xMasterNm %></td>
			<td class="sub_cell_field"><% = xCenterFee %></td>
		</tr>
<%
		Next
%>
		</table>
<%
	End If
%>
	</div>
<%
	Case P_CON_DISP_T_NOHIN
%>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="80px" />
		<col width="180px" />
		<col width="50px" />
		<col width="50px" />
		<col />
	</colgroup>
	<tr>
		<td class="sub_cell_header cell_center">納品先CD</td>
		<td class="sub_cell_header cell_center">納品先名称</td>
		<td class="sub_cell_header cell_center">ｾﾝﾀｰﾌｨｰ</td>
		<td class="sub_cell_header cell_center">部門CD</td>
		<td class="sub_cell_header cell_center">部門名称</td>
	</tr>
	</table>
<%
	If apSearchMasterCnt > 0 Then
%>
	<div style="width: 597px; height:345px; overflow:auto; padding:0; margin-left:10px; text-align:left;">
		<table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0">
		<colgroup>
			<col width="80px" />
			<col width="180px" />
			<col width="50px" />
			<col width="50px" />
			<col />
		</colgroup>
<%
		xTenpoCdPrev = ""
		
		For xIdx = 0 To UBound(apSearchMasterTbl, 2)
		    xKigyoCd = CLng(apSearchMasterTbl(0, xIdx))
		    xTenpoCd = CInt(apSearchMasterTbl(1, xIdx))
		    xTenpoNm = CStr(apSearchMasterTbl(2, xIdx))
			xBumonCd = CInt(apSearchMasterTbl(3, xIdx))
			xBumonNm = CStr(apSearchMasterTbl(4, xIdx))
			xMasterCd = CStr(apSearchMasterTbl(5, xIdx))
			xMasterNm = CStr(apSearchMasterTbl(6, xIdx))
			Select Case CStr(apSearchMasterTbl(7, xIdx))  
			Case ""
				xCenterFee = ""
			Case "1"
				xCenterFee = "対象"
			Case "0"
				xCenterFee = "対象外" 
			End Select				
			
			xCodeContent = "<a href=""javascript:asjChoiceTBumonNohin(" & xKigyoCd & ", " & xTenpoCd & ", " & xBumonCd & ", '"  & xMasterCd & "', " & apSearchMaster_DispType & ");"">" & xBumonCd & "</a>"
			xNameContent = "<a href=""javascript:asjChoiceTBumonNohin(" & xKigyoCd & ", " & xTenpoCd & ", " & xBumonCd & ", '"  & xMasterCd & "', " & apSearchMaster_DispType & ");"">" & xBumonNm & "</a>"			
%>
<%
			If xTenpoCdPrev <> xTenpoCd Then
				xTenpoCdPrev = xTenpoCd
%>
		<tr>
			<td class="sub_cell_header sub_cell_header3" colspan="5"><% = xTenpoNm %></td>
		</tr>
<%
			End If
%>
		<tr>
			<td class="sub_cell_field"><% = xMasterCd %></td>
			<td class="sub_cell_field"><% = xMasterNm %></td>
			<td class="sub_cell_field"><% = xCenterFee %></td>
			<td class="sub_cell_field cell_right"><% = xCodeContent %></td>
			<td class="sub_cell_field"><% = xNameContent %></td>
		</tr>
<%
		Next
%>
		</table>
<%
	End If
%>
	</div><%
	Case P_CON_DISP_M_NOHIN
%>
	<table width="580px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<colgroup>
		<col width="80px" />
		<col />
		<col width="50px" />
	</colgroup>
	<tr>
		<td class="sub_cell_header cell_center">納品先CD</td>
		<td class="sub_cell_header cell_center">納品先名称</td>
		<td class="sub_cell_header cell_center">ｾﾝﾀｰﾌｨｰ</td>
	</tr>
	</table>
<%
	If apSearchMasterCnt > 0 Then
%>
	<div style="width: 597px; height:345px; overflow:auto; padding:0; margin-left:10px; text-align:left;">
		<table width="580px" class="tbl_radius tbl_shadow tbl_border" style="margin:0">
		<colgroup>
			<col width="80px" />
			<col />
			<col width="50px" />
		</colgroup>
<%
		For xIdx = 0 To UBound(apSearchMasterTbl, 2)
		    xKigyoCd = CLng(apSearchMasterTbl(0, xIdx))
			xMasterCd = CStr(apSearchMasterTbl(1, xIdx))
			xMasterNm = apSearchMasterTbl(2, xIdx)
			
			xCodeContent = "<a href=""javascript:asjChoiceMaster(" & xKigyoCd & ", '" & xMasterCd & "', " & apSearchMaster_DispType & ");"">" & xMasterCd & "</a>"
			xNameContent = "<a href=""javascript:asjChoiceMaster(" & xKigyoCd & ", '" & xMasterCd & "', " & apSearchMaster_DispType & ");"">" & xMasterNm & "</a>"			

			Select Case CStr(apSearchMasterTbl(3, xIdx))  
			Case ""
				xCenterFee = ""
			Case "1"
				xCenterFee = "<a href=""javascript:asjChoiceMaster(" & xKigyoCd & ", '" & xMasterCd & "', " & apSearchMaster_DispType & ");"">対象</a>"			
			Case "0"
				xCenterFee = "<a href=""javascript:asjChoiceMaster(" & xKigyoCd & ", '" & xMasterCd & "', " & apSearchMaster_DispType & ");"">対象外</a>"			 
			End Select	

%>
		<tr>
			<td class="sub_cell_field"><% = xCodeContent %></td>
			<td class="sub_cell_field"><% = xNameContent %></td>
			<td class="sub_cell_field"><% = xCenterFee %></td>
		</tr>
<%
		Next
%>
		</table>
<%
	End If
%>
	</div>
<%
	End Select
%>
</div>
<%
End Sub
%>
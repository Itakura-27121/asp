<!-- configWarningDetails_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarningDetails_html.asp
'*  機能概要	: 勤怠ポータル（環境設定（警告詳細設定））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*          	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
%>

<%
Sub asConfigWarningDetailsHtml()
'************************************************************************
'*  関数名		: Sub asConfigWarningDetailsHtml() 
'*  機能概要	: 警告詳細設定画面のHTMLを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*          	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xStr
Dim xIdx
Dim xIdx2
Dim xMaxlength
Dim xValue1
Dim xValue2
Dim xCol1
Dim xCol2

%>
<form name="frmConfigWaningDetails" id="idfrmConfigWaningDetails" action="portal.asp" target="_self" method="POST">
	
	<div id="idConfigWaningDetailsMain">
		<table>
			<colgroup>
				<col width="100px">
				<col width="340px">
				<col width="*">
			</colgroup>
			<%If apintKigyoSetFlg = 0 And apintConfigFlg = 0 Then%>
			<tr>
				<td class="cell_field" colspan="2">
					<label for="intSettei_<%=P_CON_KIGYOKIHON%>">
						<input type="radio" name="intSettei"	 id="intSettei_<%=P_CON_KIGYOKIHON%>"
						 value="<%=P_CON_KIGYOKIHON%>" 
						 />企業基本設定
					</label>
					<label for="intSettei_<%=P_CON_PATTERN%>">
						<input type="radio" name="intSettei"	 id="intSettei_<%=P_CON_PATTERN%>"
						 value="<%=P_CON_PATTERN%>" 
						 />パターン設定
					</label>
				</td>
				<td>
					&nbsp;
				</td>
			</tr>
			<%End If%>
			<tr>
				<td class="cell_header line_patterncd">
					パターンCD
				</td>
				<td class="cell_field line_patterncd">
					<%If apintConfigFlg = 1 Then%>
						<%= Trim(CStr(Request("hidPatternCD"))) %>
						<input type="hidden" name="hidPatternCd_Warn"	id="hidPatternCd_Warn"	value="<%= apstrPatternCD_Warn %>">
						<input type="hidden" name="hidPatternCd_Warn_Syokichi" id="hidPatternCd_Warn_Syokichi" value="<%= apstrPatternCD_Warn %>">
					<%Else%>
						<input type="text"   name="hidPatternCd_Warn"	id="hidPatternCd_Warn"   value=""  class="txtNum4"  maxlength="4">
						<input type="hidden" name="hidPatternCd_Warn_Syokichi" id="hidPatternCd_Warn_Syokichi" value="-1">
					<%End If%>
				</td>
				<td class="cell_header cell_center line_kigyoset" colspan="2">
					企業基本設定
				</td>
				<td>
					<%If apintWarningDetailsSelectFlg <> "1" And apintConfigFlg = 1 Then%>
					<img class="img_button img_right" src="<% = P_CON_IMG_PATTERN_TOUROKU %>" id="imgSubNewPattern" alt="ﾊﾟﾀｰﾝ新規作登録" 
					 onclick="asjChoicePattern(<%=apstrPortal_LogonKigyoCD%>, 0, '', 7,0)" />
					 <%End If%>
				</td>
			</tr>
			<tr>
				<td class="cell_header">
					パターン名称
				</td>
				<td class="cell_field" nowrap>
					<%If apintWarningDetailsSelectFlg = "1" Then%>
						<%= aparrWaningDetailsListTbl(44, 0) %>
					<%Else%>
						<input type="text" id="hidPatternName_Warn" name="hidPatternName_Warn" value="<%= Trim(CStr(Request("hidName"))) %>" style="width:100%" maxlength="50">
					<%End If%>
				</td>
				<td>
					<%If apintWarningDetailsSelectFlg <> "1" Then%>
					<img class="img_button img_right" alt="入力リセット" src="<%=G_CON_IMG_BTN_SUB_RESET%>" onclick="afClickResetButton();">
					<%End If%>
				</td>
			</tr>
		</table>

		<br>
		
		<table class="tbl_radius tbl_border" style="margin-top:5px;">
			<colgroup>
				<col width="28%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
				<col width="6%">
			</colgroup>
			<%
			'************ 警告詳細設定（一般） ************
			%>
			<tr>
				<td class="cell_header cell_center" colspan="5">警告_シフト_一般</td>
				<td class="cell_header cell_center" colspan="4">警告_勤怠_一般</td>
				<td class="cell_header cell_center" colspan="4">労基限度_勤怠_一般</td>
			</tr>
			<%
			for xIdx = 0 to 2
				select case xIdx
				case 0
					xStr		= "日／労働時間"
					xMaxlength	= 2
				case 1
					xStr		= "週／労働時間"
					xMaxlength	= 3
				case else
					xStr		= "週／労働時間／月・年換算用"
					xMaxlength	= 3
				end select
				%>
				<tr>
					<td class="cell_header"><%= xStr %></td>
					<%
					for xIdx2 = 0 to 2

						xCol1	= xIdx + (8 * xIdx2)
						xCol2	= xIdx + (8 * xIdx2 + 3)
						xValue1 = aparrWaningDetailsListTbl(xCol1, 0)
						xValue2 = aparrWaningDetailsListTbl(xCol2, 0)
						%>
						<td class="cell_header">社員</td>
						<td class="cell_field" nowrap>
							<%If (xIdx2 = 2 And apintRoukiGendoKbn = "1") Or apintWarningDetailsSelectFlg = "1" Then%>
								<%= xValue1 %>
								<input type="hidden" name="txtValue_<%= xCol1 %>" id="txtValue_<%= xCol1 %>" value="<%= xValue1 %>">
							<%Else%>
								<input type="text" name="txtValue_<%= xCol1 %>" id="txtValue_<%= xCol1 %>"
									class="txtNum4 txtValue" maxlength="<%= xMaxlength %>" value="<%= xValue1 %>">
							<%End If%>
						</td>
						<td class="cell_header">ＰＡ</td>
						<td class="cell_field" nowrap>
							<%If (xIdx2 = 2 And apintRoukiGendoKbn = "1") Or apintWarningDetailsSelectFlg = "1" Then%>
								<%= xValue2 %>
								<input type="hidden" name="txtValue_<%= xCol2 %>" id="txtValue_<%= xCol2 %>" value="<%= xValue2 %>">
							<%Else%>
								<input type="text" name="txtValue_<%= xCol2 %>" id="txtValue_<%= xCol2 %>"
									class="txtNum4 txtValue" maxlength="<%= xMaxlength %>" value="<%= xValue2 %>">
							<%End If%>
						</td>
					<%
					next
					%>
				</tr>
			<%
			next
			
			for xIdx = 0 to 1
				select case xIdx
				case 0
					xStr	= "年間労働日数"
				case else
					xStr	= "連続勤務日数"
				end select
				%>
				<tr>
					<td class="cell_header"><%= xStr %></td>
					<%
					for xIdx2 = 0 to 2
						
						xCol1	= xIdx + (8 * xIdx2 + 6)
						xValue1 = aparrWaningDetailsListTbl(xCol1, 0)
						%>
						<td class="cell_field" colspan="4" nowrap>
							<%If (xIdx2 = 2 And apintRoukiGendoKbn = "1") Or apintWarningDetailsSelectFlg = "1" Then%>
								<%= xValue1 %>
								<input type="hidden" name="txtValue_<%= xCol1 %>" id="txtValue_<%= xCol1 %>" value="<%= xValue1 %>">
							<%Else%>
								<input type="text" name="txtValue_<%= xCol1 %>" id="txtValue_<%= xCol1 %>"
									class="txtNum5 txtValue" maxlength="3" value="<%= xValue1 %>">
							<%End If%>
						</td>
					<%
					next
					%>
				</tr>
			<%
			next

			'************ 警告詳細設定（留学生） ************
			%>
			<tr>
				<td class="cell_header cell_center" colspan="5">警告_シフト_留学生</td>
				<td class="cell_header cell_center" colspan="4">警告_勤怠_留学生</td>
				<td class="cell_header cell_center" colspan="4">労基限度_勤怠_留学生</td>
			</tr>
			<%
			for xIdx = 0 to 1
				select case xIdx
				case 0
					xStr		= "日／労働時間"
					xMaxlength	= 2
				case else
					xStr		= "週／労働時間"
					xMaxlength	= 3
				end select
				%>
				<tr>
					<td class="cell_header"><%= xStr %></td>
					<%
					for xIdx2 = 0 to 2
						
						xCol1	= xIdx + (2 * xIdx2 + 24)
						xValue1 = aparrWaningDetailsListTbl(xCol1, 0)
						%>
						<td class="cell_field" colspan="4" nowrap>
							<%If (xIdx2 = 2 And apintRoukiGendoKbn = "1") Or apintWarningDetailsSelectFlg = "1" Then%>
								<%= xValue1 %>
								<input type="hidden" name="txtValue_<%= xCol1 %>" id="txtValue_<%= xCol1 %>" value="<%= xValue1 %>">
							<%Else%>
								<input type="text" name="txtValue_<%= xCol1 %>" id="txtValue_<%= xCol1 %>"
									class="txtNum5 txtValue" maxlength="<%= xMaxlength %>"  value="<%= xValue1 %>">
							<%End If%>
						</td>
					<%
					next
					%>
				</tr>
			<%
			next
			%>
		</table>
		<br>
		<%If apintHenkeiWork = "3" Then
		'年変形%>
		<table class="tbl_radius tbl_border" style="margin-top:5px;">
			<colgroup>
				<col width="28%">
				<col width="*">
			</colgroup>
		
			<%
			'************ 月／労働時間 ************
			%>
			<tr>
				<td class="cell_header">月／労働時間</td>
				<td class="cell_field">
					<img class="img_button img_left" alt="労働時間設定" src="<%=P_CON_IMG_WORKTIME_SETTING%>" onclick="afPopupSetWorkTime();"></td>
			</tr>
		</table>
		<br>
		<%End If%>
		<table class="tbl_radius tbl_border" style="margin-top:5px;">
			<colgroup>
				<col width="25%">
				<col width="25%">
				<col width="25%">
				<col width="25%">
			</colgroup>
		
			<%
			'************ 警告詳細設定（一般） ************
			%>
			<tr>
				<td class="cell_header cell_center" colspan="2">警告_シフト_残業時間</td>
				<td class="cell_header cell_center" colspan="2">警告_勤怠_残業時間</td>
			</tr>
			<%
			for xIdx = 0 to 6
				select case xIdx
				case 0
					xStr = "残業時間／１週間"
				case 1
					xStr = "残業時間／２週間"
				case 2
					xStr = "残業時間／４週間"
				case 3
					xStr = "残業時間／１ヶ月"
				case 4
					xStr = "残業時間／２ヶ月"
				case 5
					xStr = "残業時間／３ヶ月"
				case else
					xStr = "残業時間／１年間"
				end select

				if xIdx > 2 then
					xMaxlength = 4
				else
					xMaxlength = 3
				end if				
				%>
				<tr>
					<%
					for xIdx2 = 1 to 0 step - 1
						
						xCol1	= xIdx + (7 * xIdx2 + 30)
						xValue1 = aparrWaningDetailsListTbl(xCol1, 0)
						%>
						<td class="cell_header"><%= xStr %></td>
						<td class="cell_field" nowrap>
							<%If apintWarningDetailsSelectFlg = "1" Then%>
								<%= xValue1 %>
							<%Else%>
								<input type="text" name="txtValue_<%= xCol1 %>" id="txtValue_<%= xCol1 %>"
									class="txtNum5 txtValue" maxlength="<%= xMaxlength %>"  value="<%= xValue1 %>">
							<%End If%>
						</td>
					<%
					next
					%>
				</tr>
			<%
			next
			%>
		</table>
	</div>
	
	<%
	'■hidden項目
	%>
	<input type="hidden" name="hidDispMode"	value="8">
	<input type="hidden" name="hidSubPhase" id="hidSubPhase">
	<input type="hidden" id="hidConfig_WarningFlg"	name="hidConfig_WarningFlg" value="<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>">
	<input type="hidden" id="hidKitenDay"			name="hidKitenDay"			value="<%= apstrMeisai_KitenDay %>">
	<input type="hidden" id="hidNendoStartDay"		name="hidNendoStartDay"		value="<%= apstrNendoStartDay %>">
	<input type="hidden" name="hidKigyoCd_Warn"	 id="hidKigyoCd_Warn"	value="<%= apstrPortal_LogonKigyoCD %>">
	<input type="hidden" name="hidCreateDate"	 id="hidCreateDate"		value="<%= apstrCreateDate %>">
	<input type="hidden" name="hidKigyoSetFlg"	 id="hidKigyoSetFlg"	value="<%= apintKigyoSetFlg %>">
	<%
	'■ レイヤー
	%>
	<%'労働時間設定%>
	<div id="idSetWorkTimeLayer" class="PopupWrapper">
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" id="imgCloser" class="img_button img_right PopupCloser">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
			<div style="float: left;">
				<div class="divTitleBox3">警告詳細設定(月／労働時間)</div>
			</div>
		<div id="idSetWorkTimeLayerKensaku" style="margin-top: 60px;">
		</div>
	</div>
</form>

<!--警告詳細選択に戻る用フォーム-->
<form name="frmWarningDetailSelectSenni" action="portal.asp" method="POST" target="_self" onsubmit="return false">
	<input type="hidden" name="hidDispMode"									value="11">	 <%'画面モード%>
	<input type="hidden" name="hidWarningDetailSelectToConfigSenniFlag"		value="1">   <%'警告詳細設定-警告詳細遷移ﾌﾗｸﾞ%>
	<input type="hidden" name="hidKigyoCd"									value='<%= Request("hidKigyoCd")%>'>	 			<%'選択 設定企業CD%>
	<input type="hidden" name="hidPatternCD"								value='<%= Request("hidPatternCD")%>'>   			<%'選択 変形詳細ﾊﾟﾀｰﾝCD%>
	<input type="hidden" name="intCurrentPage"								value='<%= Request("intCurrentPage")%>'>			<%'表示ページ%>
	<input type="hidden" name="strWorkCreateDate"							value='<%= Request("strWorkCreateDate") %>'>		<%'作成日時%>
	<input type="hidden" name="selSearch_DispMaxCnt"						value='<%= Request("selSearch_DispMaxCnt") %>'>		<%'表示件数%>
	<input type="hidden" name="idGyotaiSelector"							value='<%= Request("idGyotaiSelector")%>'>			<%'業態CD%>
	<input type="hidden" name="txtSearch_TenpoCodeFrom"						value='<%= Request("txtSearch_TenpoCodeFrom") %>'>	<%'店舗CD From%>
	<input type="hidden" name="txtSearch_TenpoCodeTo" 						value='<%= Request("txtSearch_TenpoCodeTo") %>'>	<%'店舗CD To%>
	<input type="hidden" name="rdoSearch_TenpoCodeType" 					value='<%= Request("rdoSearch_TenpoCodeType")%>'>	<%'店舗CD 検索条件%>
	<input type="hidden" name="txtSearch_TenpoName"							value='<%= Request("txtSearch_TenpoName")%>'>		<%'店舗名%>
	<input type="hidden" name="rdoSearch_TenpoNameType"						value='<%= Request("rdoSearch_TenpoNameType")%>'>	<%'店舗名検索条件%>
	<input type="hidden" name="hidConfig_WarningFlg" 						value='<%= Trim(CStr(request("hidConfig_WarningFlg"))) %>'>
	<input type="hidden" name="hidKitenDay"									value='<%= apstrMeisai_KitenDay %>'>
	<input type="hidden" name="hidNendoStartDay"							value='<%= apstrNendoStartDay %>'>
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub
%>

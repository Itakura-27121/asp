<!-- report_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View.asp
'*	機能概要		: 売上詳細分析：HTML出力asp
'*	備考			: 
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************

Sub asCreateReportHtml()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml
'*	機能概要		: 売上詳細分析メイン部のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.28  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xGatsudoY
Dim xGatsudoM
	xGatsudoY = Left(apstrDefaultGatsudo,4)
	xGatsudoM = Mid(apstrDefaultGatsudo,6,2)
%>
<div id="divKensaku" class="divKensakuFrame clearfix" style="width: 650px; margin-bottom: 10px;">
	<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
		<table class="tbl_radius tbl_shadow tbl_border" id="tblKensaku">
		<colgroup>
			<col width="100px" />
			<col width="505px" />
		</colgroup>
		<tr>
			<td class="common_search_cell_header" nowrap>対象月度</td>
			<td class="cell_field" nowrap>
				<%If Trim(CStr(Session("ComType"))) = "1" Then%>
				<input type="text" id="selKikanFromY" name="selKikanFromY" class="txtNum4" maxlength="4" value="<% = xGatsudoY %>" onchange="asjChangeKikanFrom()">
				<%Else%>
				<select id="selKikanFromY" name="selKikanFromY" class="selNum4" onchange="asjChangeKikanFrom()">
					<% Call csMakeNumberList((Year(Now)-URIAGE_YEARRANGE_PREV), (Year(Now)), 4, xGatsudoY, NULL) %>
				</select>
				<%End If%>
				<label>年</label>
				<select id="selKikanFromM" name="selKikanFromM" class="selNum2" onchange="asjChangeKikanFrom()">
					<% Call csMakeNumberList(1, 12, 2, xGatsudoM, NULL) %>
				</select>
				<label>月度</label>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header" nowrap>表示条件</td>
			<td class="cell_field" nowrap>
				<label for="rdoUriage_2">
					<input type="radio" name="rdoUriage" id="rdoUriage_2" value="2" <% = cfCompareToChecked(2, 2) %> onclick="asjChangeUriage()" />純売上（税込）
				</label>
				<label for="rdoUriage_3">
					<input type="radio" name="rdoUriage" id="rdoUriage_3" value="3" <% = cfCompareToChecked(2, 3) %> onclick="asjChangeUriage()" />純売上（税抜）
				</label>
				<label for="rdoUriage_0">
					<input type="radio" name="rdoUriage" id="rdoUriage_0" value="0" <% = cfCompareToChecked(2, 0) %> onclick="asjChangeUriage()" />総売上（税込）
				</label>
				<label for="rdoUriage_1">
					<input type="radio" name="rdoUriage" id="rdoUriage_1" value="1" <% = cfCompareToChecked(2, 1) %> onclick="asjChangeUriage()" />総売上（税抜）
				</label>
			</td>
		</tr>
		<%	If Not(apblnIsTenpo) Then %>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field" nowrap>
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple onchange="asjChangeTenpoSelector()"></select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header" nowrap>出力内容</td>
			<td class="cell_field" nowrap>
				<label for="rdoShuturyoku_0">
					<input type="radio" name="rdoShuturyoku" id="rdoShuturyoku_0" value="0" <% = cfCompareToChecked(2, 0) %> />店舗明細
				</label>
				<label for="rdoShuturyoku_1">
					<input type="radio" name="rdoShuturyoku" id="rdoShuturyoku_1" value="1" <% = cfCompareToChecked(2, 1) %> />総合計
				</label>
				<label for="rdoShuturyoku_2">
					<input type="radio" name="rdoShuturyoku" id="rdoShuturyoku_2" value="2" <% = cfCompareToChecked(2, 2) %> />店舗明細＋総合計
				</label>
			</td>
		</tr>
		<%	End If %>
		<tr>
			<td class="common_search_cell_header" nowrap>売上除外日選択</td>
			<td class="cell_field" nowrap>
				<label id="lblExcludeSetting">選択なし</label>
			</td>
		</tr>
		</table>
		<br>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button"
		 onclick="asjReset();" />
		<img src="<% = G_CON_IMG_BTN_SETTING_EXCLUDE_DAY %>" id="imgSettingExcludeDay" alt="売上除外日選択" class="img_right img_button" style="margin: 0px 10px"
		 onclick="asjSettingExcludeDay();" />
		<%'パラメータ%>
		<input type="hidden" name="hidPhase">
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apstrLogonKigyoCd %>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmMain">
		<input type="hidden" id="hidBackupKikanFromY" />
		<input type="hidden" id="hidBackupKikanFromM" />
		<input type="hidden" id="hidBackupUriage" />
		<input type="hidden" id="hidBackupTenpo" />
		<input type="hidden" id="hidExcludeSetting" />
		<%
			'セッションチェック用hidden項目
			Call csSessionCheck_hiddenHtml()
		%>
	</form>
</div>
<%'売上除外日選択画面用%>
<div id="divExcludeSetting" class="clearfix nodisp"></div>
<%'検索結果画面用%>
<div id="divResult" class="clearfix nodisp"></div>
<%'帳票用%>
<div id="divReport" class="clearfix nodisp"></div>
<%
End Sub
%>

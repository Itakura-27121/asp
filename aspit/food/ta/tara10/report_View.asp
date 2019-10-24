<!-- estimate_View_Editable.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View.asp
'*	機能概要		: 週間管理報告書：HTML出力asp
'*	備考			: 
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************

Sub asCreateReportHtml()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml
'*	機能概要		: 週間管理報告書メイン部のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xKikanFromY
Dim xKikanFromM
Dim xKikanFromD
Dim xKikanToY
Dim xKikanToM
Dim xKikanToD
Dim xTenpoRow
Dim xTenpoListSize
	xKikanFromY = Left(apstrDefaultDateF,4)
	xKikanFromM = Mid(apstrDefaultDateF,6,2)
	xKikanFromD = Right(apstrDefaultDateF,2)
	xKikanToY = Left(apstrDefaultDateT,4)
	xKikanToM = Mid(apstrDefaultDateT,6,2)
	xKikanToD = Right(apstrDefaultDateT,2)
	If Not(apblnIsTenpo) Then
		If apblnExistFcTenpo Then
			xTenpoRow = 6
			xTenpoListSize = 12
		Else
			xTenpoRow = 5
			xTenpoListSize = 10
		End If
	End If
%>
<div id="divKensaku" class="divKensakuFrame clearfix" style="width:<% = cfIIf(apblnIsTenpo, 420, 800) %>px;">
	<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
		<table class="tbl_radius tbl_shadow tbl_border" id="tblKensaku">
		<colgroup>
			<col width="80px" />
			<col width="280px" />
			<%	If Not(apblnIsTenpo) Then %>
			<col width="70px" />
			<col width="280px" />
			<%	End If %>
		</colgroup>
		<tr>
			<td class="common_search_cell_header" rowspan="3" nowrap>対象期間</td>
			<td class="cell_field" nowrap>
				<%If Trim(CStr(Session("ComType"))) = "1" Then%>
				<input type="text" id="selKikanFromY" name="selKikanFromY" class="txtNum4" maxlength="4" value="<% = xKikanFromY %>" onchange="asjChangeKikanFrom()">
				<%Else%>
				<select id="selKikanFromY" name="selKikanFromY" class="selNum4" onchange="asjChangeKikanFrom()">
					<% Call csMakeNumberList((Year(Now)-URIAGE_YEARRANGE_PREV), (Year(Now)), 4, xKikanFromY, NULL) %>
				</select>
				<%End If%>
				<label>年</label>
				<select id="selKikanFromM" name="selKikanFromM" onchange="asjChangeKikanFrom()">
					<% Call csMakeNumberList(1, 12, 2, xKikanFromM, NULL) %>
				</select>
				<label>月</label>
				<select id="selKikanFromD" name="selKikanFromD" onchange="asjChangeKikanFrom()">
					<% Call csMakeNumberList(1, 31, 2, xKikanFromD, NULL) %>
				</select>
				<label>日</label>
				<span id="idKikanFromWeekDay"></span>
				　
				<img id="idCalenderKikanFrom" src="<% = G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjClickCalenderKikanFrom()" />
			</td>
			<%	If Not(apblnIsTenpo) Then %>
			<td class="cell_header_search TenpoSearchAreaOpener" rowspan="<%= xTenpoRow %>" nowrap>
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field" rowspan="<%= xTenpoRow %>" nowrap>
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%= xTenpoListSize %>" multiple></select>
				<input type="hidden" id="idSelect_Tenpo_InitValue"    name="Select_Tenpo_InitValue"    value="">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
			</td>
			<%	End If %>
		</tr>
		<tr>
			<td class="cell_field" nowrap>
				<%If Trim(CStr(Session("ComType"))) = "1" Then%>
				<input type="text" id="selKikanToY" name="selKikanToY" class="txtNum4" maxlength="4" value="<% = xKikanToY %>" onchange="asjChangeKikanTo()">
				<%Else%>
				<select id="selKikanToY" name="selKikanToY" class="selNum4" onchange="asjChangeKikanTo()">
					<% Call csMakeNumberList((Year(Now)-URIAGE_YEARRANGE_PREV), (Year(Now)), 4, xKikanToY, NULL) %>
				</select>
				<%End If%>
				<label>年</label>
				<select id="selKikanToM" name="selKikanToM" onchange="asjChangeKikanTo()">
					<% Call csMakeNumberList(1, 12, 2, xKikanToM, NULL) %>
				</select>
				<label>月</label>
				<select id="selKikanToD" name="selKikanToD" onchange="asjChangeKikanTo()">
					<% Call csMakeNumberList(1, 31, 2, xKikanToD, NULL) %>
				</select>
				<label>日</label>
				<span id="idKikanToWeekDay"></span>
				　
				<img id="idCalenderKikanTo" src="<% = G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjClickCalenderKikanTo()" />
			</td>
		</tr>
		<tr>
			<td class="cell_field" nowrap>
				<label for="rdoDay_1">
					<input type="radio" name="rdoDay" id="rdoDay_1" value="1" <% = cfCompareToChecked(2, 1) %> />同日
				</label>
				<label for="rdoDay_2">
					<input type="radio" name="rdoDay" id="rdoDay_2" value="2" <% = cfCompareToChecked(2, 2) %> />同曜日
				</label>
				&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;※前年実績
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header" nowrap>表示条件</td>
			<td class="cell_field" nowrap>
				<label for="rdoUriage_2">
					<input type="radio" name="rdoUriage" id="rdoUriage_2" value="2" <% = cfCompareToChecked(2, 2) %> />純売上（税込）
				</label>
				<label for="rdoUriage_3">
					<input type="radio" name="rdoUriage" id="rdoUriage_3" value="3" <% = cfCompareToChecked(2, 3) %> />純売上（税抜）
				</label>
				<br>
				<label for="rdoUriage_0">
					<input type="radio" name="rdoUriage" id="rdoUriage_0" value="0" <% = cfCompareToChecked(2, 0) %> />総売上（税込）
				</label>
				<label for="rdoUriage_1">
					<input type="radio" name="rdoUriage" id="rdoUriage_1" value="1" <% = cfCompareToChecked(2, 1) %> />総売上（税抜）
				</label>
			</td>
		</tr>
		<%	If Not(apblnIsTenpo) Then %>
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
		<%		If apblnExistFcTenpo Then %>
		<tr>
			<td class="common_search_cell_header" nowrap>金額表示区分</td>
			<td class="cell_field" nowrap>
				<label for="rdoKingakuKbn_0">
					<input type="radio" name="rdoKingakuKbn" id="rdoKingakuKbn_0" value="0" <% = cfCompareToChecked(0, 0) %> />本部仕入金額
				</label>
				<label for="rdoKingakuKbn_1">
					<input type="radio" name="rdoKingakuKbn" id="rdoKingakuKbn_1" value="1" <% = cfCompareToChecked(0, 1) %> />店舗仕入金額
				</label>
			</td>
		</tr>
		<%		End If %>
		<%	End If %>
		</table>
		<br>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button"
		 onclick="asjReset();" />
		<%'パラメータ%>
		<input type="hidden" name="hidPhase">
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apstrLogonKigyoCd %>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
		<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmMain">
		<input type="hidden" id="hidReportFileCreateDate" />
		<input type="hidden" id="hidReportFilePath" />
		<input type="hidden" id="hidReportKikanFrom" />
		<input type="hidden" id="hidReportKikanTo" />
		<input type="hidden" id="hidReportDay" />
		<input type="hidden" id="hidReportUriage" />
		<input type="hidden" id="hidReportShuturyoku" />
		<input type="hidden" id="hidReportKingakuKbn" />
		<input type="hidden" id="hidReportTenpo" />
		<%
			'セッションチェック用hidden項目
			Call csSessionCheck_hiddenHtml()
		%>
	</form>
</div>
<%
End Sub
%>


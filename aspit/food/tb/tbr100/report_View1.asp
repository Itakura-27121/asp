<!-- report_View1.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View1.asp
'*	機能概要		: 勤怠集計表(部署)：HTML出力asp(検索条件)
'*	備考			: 
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************

Sub asCreateReportHtml_1()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml_1
'*	機能概要		: 検索条件画面の処理画面作成
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Const KEIKOKUSHA_USE = False	'警告者の機能はまだ未実装
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
<div id="divKensaku" class="divKensakuFrame nodisp clearfix" style="margin-bottom: 10px;">
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
	<tbody>
		<tr>
			<td width="100px" class="cell_header">日付指定</td>
			<td class="cell_field">
				<div id="idKikanJyokenArea">
				<label for="rdoKikanJyoken_0">
					<input type="radio" name="rdoKikanJyoken" id="rdoKikanJyoken_0"
					 value="0" <% = cfCompareToChecked(apintKikanJyoken, 0) %>>月度指定
				</label>
				<label for="rdoKikanJyoken_1">
					<input type="radio" name="rdoKikanJyoken" id="rdoKikanJyoken_1"
					 value="1" <% = cfCompareToChecked(apintKikanJyoken, 1) %>>日付範囲指定
				</label>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header">対象期間</td>
			<td class="cell_field">
				<span id="idTargetKikanArea_From">
					<%If Trim(CStr(Session("ComType"))) = "1" Then%>
					<input type="text" id="idFromY" name="selFromY" class="txtNum4" maxlength="4" value="<% = apstrFromY %>">年
					<%Else%>
					<select id="idFromY" name="selFromY">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, apstrFromY, NULL) %>
					</select>
					年
					<%End If%>
					<select id="idFromM" name="selFromM">
						<% Call csMakeNumberList(1, 12, 2, apstrFromM, NULL) %>
					</select>
					月<span id="idTargetKikanArea_From_Gatsudo">度</span>
					<span id="idTargetKikanArea_From_Day">
						<select id="idFromD" name="selFromD">
							<% Call csMakeNumberList(1, 31, 2, apstrFromD, NULL) %>
						</select>
						日
						<span id="idFromYoubi"></span>&nbsp;
						<img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjSetCalender('idCalender1');">
						<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
				</span>
				<span id="idTargetKikanArea_To">
					～<br />
					<%If Trim(CStr(Session("ComType"))) = "1" Then%>
					<input type="text" id="idToY" name="selToY" class="txtNum4" maxlength="4" value="<% = apstrToY %>">年
					<%Else%>
					<select id="idToY" name="selToY">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, apstrToY, NULL) %>
					</select>
					年
					<%End If%>
					<select id="idToM" name="selToM">
						<% Call csMakeNumberList(1, 12, 2, apstrToM, NULL) %>
					</select>
					月
					<span id="idTargetKikanArea_To_Day">
						<select id="idToD" name="selToD">
							<% Call csMakeNumberList(1, 31, 2, apstrToD, NULL) %>
						</select>
						日
						<span id="idToYoubi"></span>&nbsp;
						<img id="idCalender3" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="asjSetCalender('idCalender3');">
						<img id="idCalender4" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					</span>
				</span>
			</td>
		</tr>
		<% If apintFcMode = 1 Or apintFcMode = 2 Then %>
		<tr>
			<td class="cell_header">
				<% = cfIIF(apintFcMode = 1, "企業名(R)", "企業名(E)") %>
			</td>
			<td class="cell_field">
				<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
				</select>
				<%'企業セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Kigyo_InitValue" value="<% = apstrKigyo %>">
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" value="1">
			</td>
		</tr>
		<% End If %>
		<% If Not(apblnIsTenpo) Then %>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener">
				店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_multiselect">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
				</select>
				<%'店舗セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Tenpo_InitValue" value="<% = apstrTenpo %>">
			</td>
		</tr>
		<% End If %>
		<tr>
			<td class="cell_header">従業員区分</td>
			<td class="cell_field">
				<div id="idShowShainKbnArea">
				<label for="rdoShowShainKbn_0">
					<input type="radio" name="rdoShowShainKbn" id="rdoShowShainKbn_0"
					 value="0" <% = cfCompareToChecked(apintShowShainKbn, 0) %>>社員
				</label>
				<label for="rdoShowShainKbn_1">
					<input type="radio" name="rdoShowShainKbn" id="rdoShowShainKbn_1"
					 value="1" <% = cfCompareToChecked(apintShowShainKbn, 1) %>>PA
				</label>
				<label for="rdoShowShainKbn_9">
					<input type="radio" name="rdoShowShainKbn" id="rdoShowShainKbn_9"
					 value="9" <% = cfCompareToChecked(apintShowShainKbn, 9) %>>全員
				</label>
				</div>
			</td>
		</tr>
		<% If Not(apblnIsTenpo) Then %>
		<tr>
			<td class="cell_header">店舗改頁区分</td>
			<td class="cell_field">
				<div id="idTenpoPageBreakKbnArea">
				<label for="rdoTenpoPageBreakKbn_0">
					<input type="radio" name="rdoTenpoPageBreakKbn" id="rdoTenpoPageBreakKbn_0"
					 value="0" <% = cfCompareToChecked(apintTenpoPageBreakKbn, 0) %>>改頁なし
				</label>
				<label for="rdoTenpoPageBreakKbn_1">
					<input type="radio" name="rdoTenpoPageBreakKbn" id="rdoTenpoPageBreakKbn_1"
					 value="1" <% = cfCompareToChecked(apintTenpoPageBreakKbn, 1) %>>改頁あり
				</label>
				</div>
			</td>
		</tr>
		<% End If %>
	</tbody>
	</table>
	
	<%'リセットボタン%>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_button" style="margin-top:5px; float:right;" />
</div>
<%'hidden項目 %>
<input type="hidden" name="hidPageMove" value="<% = cfIIf(apintPageMove = 1, 1, 0) %>">
<input type="hidden" name="hidPhase">
<input type="hidden" id="hidGatsudoY" value="<%= Left(apstrGatsudo, 4) %>">
<input type="hidden" id="hidGatsudoM" value="<%= Mid(apstrGatsudo, 6, 2) %>">
<input type="hidden" id="hidGatsudoFromY" value="<%= Left(apstrGatsudoF, 4) %>">
<input type="hidden" id="hidGatsudoFromM" value="<%= Mid(apstrGatsudoF, 6, 2) %>">
<input type="hidden" id="hidGatsudoFromD" value="<%= Right(apstrGatsudoF, 2) %>">
<input type="hidden" id="hidGatsudoToY" value="<%= Left(apstrGatsudoT, 4) %>">
<input type="hidden" id="hidGatsudoToM" value="<%= Mid(apstrGatsudoT, 6, 2) %>">
<input type="hidden" id="hidGatsudoToD" value="<%= Right(apstrGatsudoT, 2) %>">
<input type="hidden" id="hidShimeDay" value="<%= apShimeDay %>">
<input type="hidden" id="hidGatsudoFlg" value="<%= apGatsudoFlg %>">
<% If apintFcMode = 0 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= apstrLogonKigyoCd %>">
<% ElseIf apintFcMode = 3 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="0">
<% End If %>
<% If apblnIsTenpo Then %>
<input type="hidden" name="selTenpo" value="<% = apstrLogonTenpoCd %>">
<input type="hidden" name="rdoTenpoPageBreakKbn" value="0">
<% End If %>
<%'画面遷移対応 %>

<%'共通セレクトボックス用hidden項目 %>
<input type="hidden" id="idSelect_Common_Mode"         value="<% = apintFcMode %>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" value="<% = apstrLogonKigyoCd %>">
<input type="hidden" id="idSelect_Common_LogonUserId"  value="<% = apstrLogonUserId %>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   value="<% = apintTenpoKbn %>">
<input type="hidden" id="idSelect_Common_KitenDay"     value="<% = apstrGatsudoF %>">
<input type="hidden" id="idSelect_Common_FormId"       value="frmMain">
<%'店舗検索レイヤー用hidden項目 %>
<input type="hidden" id="idSearch_Tenpo_LayerTop"      value="100">
<input type="hidden" id="idSearch_Tenpo_LayerLeft"     value="100">
<input type="hidden" id="idSelect_Tenpo_HideIdName"    value="divKensakuMeisai">
<%'カレンダーレイヤー用hidden項目%>
<input type="hidden" id="idCalender_HideIdName" value="idDivMain">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>

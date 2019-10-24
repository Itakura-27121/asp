<!-- report_View1.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: report_View1.asp
'*	機能概要		: 勤怠一覧表：HTML出力asp(検索条件)
'*	備考			: 
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*					: Rev 13.1.24 検索条件の年がシステム年-1になっている不具合を修正 by 田坂
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************

Sub asCreateReportHtml_1()
'************************************************************************
'*	関数名			: Sub asCreateReportHtml_1
'*	機能概要		: 検索条件画面の処理画面作成
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.2.24 No.303 新勤怠管理 by 吉村
'*					: Rev 13.1.24 検索条件の年がシステム年-1になっている不具合を修正 by 田坂
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
<div id="divKensaku" class="divKensakuFrame clearfix">
	<table class="tbl_radius tbl_shadow tbl_border" width="100%">
	<tbody>
		<tr>
			<td class="cell_header">検索条件</td>
			<td class="cell_field" colspan="3">
				<div id="idSearchJyokenArea">
				<label for="rdoSearchJyoken_0">
					<input type="radio" name="rdoSearchJyoken" id="rdoSearchJyoken_0"
					 value="0" <% = cfCompareToChecked(apintSearchJyoken, 0) %>>日別
				</label>
				<label for="rdoSearchJyoken_1">
					<input type="radio" name="rdoSearchJyoken" id="rdoSearchJyoken_1"
					 value="1" <% = cfCompareToChecked(apintSearchJyoken, 1) %>>従業員別(月度)
				</label>
				<label for="rdoSearchJyoken_2">
					<input type="radio" name="rdoSearchJyoken" id="rdoSearchJyoken_2"
					 value="2" <% = cfCompareToChecked(apintSearchJyoken, 2) %>>従業員別(範囲指定)
				</label>
				<label for="rdoSearchJyoken_3">
					<input type="radio" name="rdoSearchJyoken" id="rdoSearchJyoken_3"
					 value="3" <% = cfCompareToChecked(apintSearchJyoken, 3) %>>警告者
				</label>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header">対象期間</td>
			<td class="cell_field" colspan="3">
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
					～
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
			<td class="cell_field" colspan="3">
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
			<td class="cell_field cell_multiselect" colspan="3">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
				</select>
				<%'店舗セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_Tenpo_InitValue" value="<% = apstrTenpo %>">
			</td>
		</tr>
		<% End If %>
		<tr>
			<td width="100px" class="cell_header" rowspan="2">
                    <span class="BushoNarrowArea">
                        <img class="img_button" src="<%= G_CON_IMG_BTN_NARROW%>" id="imgNarrow"　width="30px" height="20px" style="display: none;">
                        <img class="img_button" src="<%= G_CON_IMG_BTN_ALL_DISP%>" id="imgAllDisp"　width="30px" height="20px" style="display: none;">
                    </span>
                <br />
				部署名
			</td>
			<td class="cell_field cell_multiselect" rowspan="2">
				<select id="idBushoSelector" name="selBusho" class="sel_100per" size="6" style="margin:2px 0px" multiple>
				</select>
				<%'部署セレクト用hidden項目%>
				<input type="hidden" aspitignore="true" id="idBushoSelector_InitValue"                 value="<% = apstrBusho %>">
				<input type="hidden" aspitignore="true" id="idBushoSelector_FlagNoSelect"              value="1">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ValueType"                 value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
                <% If Not apblnOnlyKigyoBusho Then %>
				    <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"             value="idTenpoSelector">
                <% End If %>
				<input type="hidden" aspitignore="true" id="idBushoSelector_IdKigyoSelect"             value="idKigyoSelector">
                <input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn"            name="idBushoSelector_ShiborikomiKbn" value="<% = apintShiborikomiKbn %>">                            
                
				<input type="hidden" aspitignore="true" id="idBushoSelector_IdBushoNarrowArea"         value="idBushoNarrowArea">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ImgNarrow"                 value="imgNarrow">
				<input type="hidden" aspitignore="true" id="idBushoSelector_ImgAllDisp"                value="imgAllDisp">
				<input type="hidden" aspitignore="true" id="idBushoSelector_OnlyKigyoBusho"            value="<% = apblnOnlyKigyoBusho %>">
                
			    <input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho"/>

			</td>
			<td width="100px" class="cell_header">
				管理区分条件
			</td>
			<td width="300px" class="cell_field" colspan="1">
				<div id="idKanriKbnTypeArea">
				<label for="rdoKanriKbnType_0">
					<input type="radio" name="rdoKanriKbnType" id="rdoKanriKbnType_0"
					 value="0" <% = cfCompareToChecked(apintKanriKbnType, 0) %>>OR
				</label>
				<label for="rdoKanriKbnType_1">
					<input type="radio" name="rdoKanriKbnType" id="rdoKanriKbnType_1"
					 value="1" <% = cfCompareToChecked(apintKanriKbnType, 1) %>>AND
				</label>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header">
				管理区分
			</td>
			<td class="cell_field cell_multiselect" colspan="1">
				<div id="idKanriKubunArea">
				<select id="idKanriKubun2Selector" name="selKanriKbn" class="sel_100per" size="4" multiple>
				</select>
				<%'管理区分セレクト用hidden項目 %>
				<input type="hidden" id="idSelect_KanriKubun2_InitValue" value="<% = apstrKanriKbn %>">
				</div>
				<table id="tblKanriKubun123" width="100%" height="100%">
				<tr>
					<td>
						<select id="idKanriKubun2Selector1" name="selKanriKbn1" class="sel_100per">
						</select>
						<input type="hidden" id="idSelect_KanriKubun2_InitValue1" value="<% = apstrKanriKbn1 %>">
					</td>
				</tr>
				<tr>
					<td>
						<select id="idKanriKubun2Selector2" name="selKanriKbn2" class="sel_100per">
						</select>
						<input type="hidden" id="idSelect_KanriKubun2_InitValue2" value="<% = apstrKanriKbn2 %>">
					</td>
				</tr>
				<tr>
					<td>
						<select id="idKanriKubun2Selector3" name="selKanriKbn3" class="sel_100per">
						</select>
						<input type="hidden" id="idSelect_KanriKubun2_InitValue3" value="<% = apstrKanriKbn3 %>">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="cell_header">従業員区分</td>
			<td class="cell_field">
				<div id="idShowShainKbnArea">
				<%	If apblnIsTenpo And apintKintaiShuseiKbn = 1 Then %>
				<label for="rdoShowShainKbn_1">
					<input type="radio" name="rdoShowShainKbn" id="rdoShowShainKbn_0"
					 value="1" disabled>社員
					<input type="radio" name="rdoShowShainKbn" id="rdoShowShainKbn_1"
					 value="1" checked>PA
					<input type="radio" name="rdoShowShainKbn" id="rdoShowShainKbn_9"
					 value="1" disabled>全員
				</label>
				<%	Else %>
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
				<%	End If %>
				</div>
			</td>
			<td class="cell_header">
				<span id="lblHyojiShozoku">表示所属</span>
			</td>
			<td class="cell_field">
				<div id="idHyojiShozokuArea" class="nodisp">
				<label for="rdoHyojiShozoku_0">
					<input type="radio" name="rdoHyojiShozoku" id="rdoHyojiShozoku_0"
					 value="0" <% = cfCompareToChecked(apintHyojiShozoku, 0) %>>現所属
				</label>
				<label for="rdoHyojiShozoku_1">
					<input type="radio" name="rdoHyojiShozoku" id="rdoHyojiShozoku_1"
					 value="1" <% = cfCompareToChecked(apintHyojiShozoku, 1) %>>入力実績
				</label>
				</div>
				<div id="idOutTaniArea" class="nodisp">
				<label for="chkOutTani_Busho">
					<input type="checkbox" name="chkOutTani_Busho" id="chkOutTani_Busho"
					 value="1" <% = cfCompareToChecked(apintOutTani_Busho, 1) %>>部署
				</label>
				<label for="chkOutTani_KanriKbn">
					<input type="checkbox" name="chkOutTani_KanriKbn" id="chkOutTani_KanriKbn"
					 value="1" <% = cfCompareToChecked(apintOutTani_KanriKbn, 1) %>>管理区分
				</label>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header">打刻差異表示</td>
			<td class="cell_field" colspan="3">
				<span id="idDakokuSaiHyojiArea">
				<label for="rdoDakokuSaiHyoji_0">
					<input type="radio" name="rdoDakokuSaiHyoji" id="rdoDakokuSaiHyoji_0"
					 value="0" <% = cfCompareToChecked(apintDakokuSaiHyoji, 0) %>>しない
				</label>
				<label for="rdoDakokuSaiHyoji_1">
					<input type="radio" name="rdoDakokuSaiHyoji" id="rdoDakokuSaiHyoji_1"
					 value="1" <% = cfCompareToChecked(apintDakokuSaiHyoji, 1) %>>する
				</label>
				</span>
				<span id="idDakokuNashiHyoji">
				<label for="chkDakokuNashiHyoji">
					（<input type="checkbox" name="chkDakokuNashiHyoji" id="chkDakokuNashiHyoji"
					 value="1" <% = cfCompareToChecked(apintDakokuNashiHyoji, 1) %>>自動生成データ/打刻なしデータを含む）
				</label>
				</span>
			</td>
		</tr>
		<tr>
			<td class="cell_header">明細打刻表示</td>
			<td class="cell_field">
				<div id="idMeisaiDakokuHyojiArea">
				<label for="rdoMeisaiDakokuHyoji_0">
					<input type="radio" name="rdoMeisaiDakokuHyoji" id="rdoMeisaiDakokuHyoji_0"
					 value="0" <% = cfCompareToChecked(apintMeisaiDakokuHyoji, 0) %>>しない
				</label>
				<label for="rdoMeisaiDakokuHyoji_1">
					<input type="radio" name="rdoMeisaiDakokuHyoji" id="rdoMeisaiDakokuHyoji_1"
					 value="1" <% = cfCompareToChecked(apintMeisaiDakokuHyoji, 1) %>>する
				</label>
				</div>
			</td>
			<td class="cell_header">実績「0」表示</td>
			<td class="cell_field">
				<div id="idJissekiZeroHyojiArea">
				<label for="rdoJissekiZeroHyoji_0">
					<input type="radio" name="rdoJissekiZeroHyoji" id="rdoJissekiZeroHyoji_0"
					 value="0" <% = cfCompareToChecked(apintJissekiZeroHyoji, 0) %>>しない
				</label>
				<label for="rdoJissekiZeroHyoji_1">
					<input type="radio" name="rdoJissekiZeroHyoji" id="rdoJissekiZeroHyoji_1"
					 value="1" <% = cfCompareToChecked(apintJissekiZeroHyoji, 1) %>>する
				</label>
				</div>
			</td>
		</tr>
		<tr>
			<td class="cell_header_search JugyoinSearchAreaOpener_Param">
				従業員名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<%'従業員検索レイヤー用hidden項目 %>
				<input type="hidden" class="Id_Label"   value="idJyugyoinName">
				<input type="hidden" class="Id_Value"   value="txtJyugyoin">
				<input type="hidden" class="Id_Kigyo"   value="idKigyoSelector">
				<input type="hidden" class="Id_Tenpo"   value="idTenpoSelector">
				<input type="hidden" class="Id_Busho"   value="idBushoSelector">
				<input type="hidden" class="LayerTop"   value="100">
				<input type="hidden" class="LayerLeft"  value="100">
			</td>
			<td class="cell_field" colspan="3">
				<div id="idJyugyoinArea">
					<input type="text" id="txtJyugyoin" name="txtJyugyoin" maxlength="8" class="txtNum8" value="<% = apstrJyugyoin %>" />
					<span id="idJyugyoinName"><% = apstrJyugyoinLbl %></span>
				</div>
			</td>
		</tr>
	</tbody>
	</table>
	
	<%'リセットボタン%>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_button" style="margin-top:5px; float:right;" />
</div>
<%'hidden項目 %>
<input type="hidden" name="hidPageMove" value="<% = cfIIf(apintPageMove = 1, 1, 0) %>">
<input type="hidden" name="hidPhase">
<input type="hidden" id="hidSysDateY" value="<%= Left(apstrSysDate, 4) %>">
<input type="hidden" id="hidSysDateM" value="<%= Mid(apstrSysDate, 6, 2) %>">
<input type="hidden" id="hidSysDateD" value="<%= Right(apstrSysDate, 2) %>">
<input type="hidden" id="hidGatsudoY" value="<%= Left(apstrGatsudo, 4) %>">
<input type="hidden" id="hidGatsudoM" value="<%= Mid(apstrGatsudo, 6, 2) %>">
<input type="hidden" id="hidGatsudoFromY" value="<%= Left(apstrGatsudoF, 4) %>">
<input type="hidden" id="hidGatsudoFromM" value="<%= Mid(apstrGatsudoF, 6, 2) %>">
<input type="hidden" id="hidGatsudoFromD" value="<%= Right(apstrGatsudoF, 2) %>">
<input type="hidden" id="hidGatsudoToY" value="<%= Left(apstrGatsudoT, 4) %>">
<input type="hidden" id="hidGatsudoToM" value="<%= Mid(apstrGatsudoT, 6, 2) %>">
<input type="hidden" id="hidGatsudoToD" value="<%= Right(apstrGatsudoT, 2) %>">
<input type="hidden" id="hidJyugyoinDefaultYear">
<input type="hidden" id="hidJyugyoinDefaultMonth">
<input type="hidden" id="hidJyugyoinDefaultDay">
<% If apintFcMode = 0 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= apstrLogonKigyoCd %>">
<% ElseIf apintFcMode = 3 Then %>
<input type="hidden" id="idKigyoSelector" name="selKigyo" value="0">
<% End If %>
<% If apblnIsTenpo Then %>
<input type="hidden" name="selTenpo" value="<% = apstrLogonTenpoCd %>">
<% End If %>
<%'画面遷移対応 %>
<input type="hidden" name="hidSearchJyoken" value="<% = cfNullToDefault(Request("hidSearchJyoken"), "") %>">
<input type="hidden" name="hidFromY" value="<% = cfNullToDefault(Request("hidFromY"), "") %>">
<input type="hidden" name="hidFromM" value="<% = cfNullToDefault(Request("hidFromM"), "") %>">
<input type="hidden" name="hidFromD" value="<% = cfNullToDefault(Request("hidFromD"), "") %>">
<input type="hidden" name="hidToY" value="<% = cfNullToDefault(Request("hidToY"), "") %>">
<input type="hidden" name="hidToM" value="<% = cfNullToDefault(Request("hidToM"), "") %>">
<input type="hidden" name="hidToD" value="<% = cfNullToDefault(Request("hidToD"), "") %>">
<input type="hidden" name="hidKigyoCd" value="<% = cfNullToDefault(Request("hidKigyoCd"), "") %>">
<input type="hidden" name="hidTenpoCd" value="<% = cfNullToDefault(Request("hidTenpoCd"), "") %>">
<input type="hidden" name="hidBushoCd" value="<% = cfNullToDefault(Request("hidBushoCd"), "") %>">
<input type="hidden" name="hidKanriKbnType" value="<% = cfNullToDefault(Request("hidKanriKbnType"), "0") %>">
<input type="hidden" name="hidKanriKbn" value="<% = cfNullToDefault(Request("hidKanriKbn"), "0") %>">
<input type="hidden" name="hidKanriKbn1" value="<% = cfNullToDefault(Request("hidKanriKbn1"), "0") %>">
<input type="hidden" name="hidKanriKbn2" value="<% = cfNullToDefault(Request("hidKanriKbn2"), "0") %>">
<input type="hidden" name="hidKanriKbn3" value="<% = cfNullToDefault(Request("hidKanriKbn3"), "0") %>">
<input type="hidden" name="hidShainKbn" value="<% = cfNullToDefault(Request("hidShainKbn"), "9") %>">
<input type="hidden" name="hidHyojiShozoku" value="<% = cfNullToDefault(Request("hidHyojiShozoku"), "1") %>">
<input type="hidden" name="hidShainCd" value="<% = cfNullToDefault(Request("hidShainCd"), "") %>">
<input type="hidden" name="hidBackInfo" value="<% = Request("hidBackInfo") %>">
<input type="hidden" name="hidBackUrl" value="<% = Request("hidBackUrl") %>">

<%'共通セレクトボックス用hidden項目 %>
<input type="hidden" id="idSelect_Common_Mode"         value="<% = apintFcMode %>">
<input type="hidden" id="idSelect_Common_LogonKigyoCd" value="<% = apstrLogonKigyoCd %>">
<input type="hidden" id="idSelect_Common_LogonUserId"  value="<% = apstrLogonUserId %>">
<input type="hidden" id="idSelect_Common_TenpoKubun"   value="<% = apintTenpoKbn %>">
<input type="hidden" id="idSelect_Common_KitenDay"     value="<% = apstrGatsudoF %>">
<input type="hidden" id="idSelect_Common_FormId"       value="frmMain">
<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
<%'店舗検索レイヤー用hidden項目 %>
<input type="hidden" id="idSearch_Tenpo_LayerTop"      value="100">
<input type="hidden" id="idSearch_Tenpo_LayerLeft"     value="100">
<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
<%'従業員検索レイヤー用hidden項目 %>
<input type="hidden" id="idSearch_Jyugyoin2_LayerTop"    value="100">
<input type="hidden" id="idSearch_Jyugyoin2_LayerLeft"   value="100">
<input type="hidden" id="idSearch_Jyugyoin2ValueFieldId" value="txtJyugyoin">
<input type="hidden" id="idSearch_Jyugyoin2NameFieldId"  value="idJyugyoinName">
<input type="hidden" id="idSearch_Jyugyoin2DefaultYearFieldId"  value="hidJyugyoinDefaultYear">
<input type="hidden" id="idSearch_Jyugyoin2DefaultMonthFieldId" value="hidJyugyoinDefaultMonth">
<input type="hidden" id="idSearch_Jyugyoin2DefaultDayFieldId"   value="hidJyugyoinDefaultDay">
<input type="hidden" id="idSearch_Jyugyoin2_HideIdName"  value="divKensakuMeisai">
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
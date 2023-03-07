<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*  　　　　    : Rev 15.8.11  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*            　: Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.10.6 部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 西野
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:700px">
<table style="width:100%;"><tr><td><!--ﾀﾌﾞﾚｯﾄ/iPadﾚｲｱｳﾄ対応-->
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header" rowspan="2">
			対象期間
		</td>
		<td class="cell_field" colspan="3">
			<div class="left">
				<label for="intKikanShiteiMethod_<%=P_CON_GATUDO_SHITEI%>">
					<input type="radio" name="intKikanShiteiMethod"
					 id="intKikanShiteiMethod_<%=P_CON_GATUDO_SHITEI%>"
					 value="<%=P_CON_GATUDO_SHITEI%>"
					 <% = cfCompareToChecked(apintKikanShiteiMethod, P_CON_GATUDO_SHITEI) %>
					 />月度指定
				</label>
				<label for="intKikanShiteiMethod_<%=P_CON_KIKAN_SHITEI%>">
					<input type="radio" name="intKikanShiteiMethod"
					 id="intKikanShiteiMethod_<%=P_CON_KIKAN_SHITEI%>"
					 value="<%=P_CON_KIKAN_SHITEI%>"
					 <% = cfCompareToChecked(apintKikanShiteiMethod, P_CON_KIKAN_SHITEI) %>
					 />期間指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3">
			<div id="divTaisyoKikan_Kikan" style="display:none;">
				<% If apstrComType = CON_ASPIT Then 
				'管理者ログイン%>
					<input type="text" id="dateKikanDateFrom_Y" aspitdate="true" value="<%=cfYear(apstrKikanDateFrom)%>" class="txtNum4" maxlength="4">
				<%Else%>
					<select id="dateKikanDateFrom_Y" aspitdate="true">
						<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrKikanDateFrom), NULL) %>
					</select>
				<%End If%>年
				<select id="dateKikanDateFrom_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKikanDateFrom), NULL) %>
				</select>月
				<select id="dateKikanDateFrom_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKikanDateFrom), NULL) %>
				</select>日
				<span id="dateKikanDateFrom_W">　</span>
				<img name="imgUpdateDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
				　から　
				<select id="dateKikanDateFrom_Kikan">
					<% Call csMakeNumberList(1, 31, 2, apstrKikanDateNissu, NULL) %>
				</select>日間　
				[<span id = "lbldateKikanDateTo"></span><span id="dateKikanDateTo_W"></span>]
				  <input type="hidden" id="dateKikanDateTo_Y" value="">
				  <input type="hidden" id="dateKikanDateTo_M" value="">
				  <input type="hidden" id="dateKikanDateTo_D" value="">
				  <input type="hidden" id="dateKikanDateTo" value="">
				<input type="hidden" id="idKijunDate" value="">
			</div>
			
			<div id="divTaisyoKikan_Gatudo" style="display:none;">
				<% If apstrComType = CON_ASPIT Then 
				'管理者ログイン%>
					<input type="text" id="dateGatudoDateFrom_Y" aspitdate="true" value="<%=cfYear(apstrGatudoDate)%>" class="txtNum4" maxlength="4">
				<%Else%>
					<select id="dateGatudoDateFrom_Y" aspitdate="true">
						<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrGatudoDate), NULL) %>
					</select>
				<%End If%>
				年
				<select id="dateGatudoDateFrom_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrGatudoDate), NULL) %>
				</select>月度
			</div>
		</td>
	</tr>
	<%If apintFcMode = G_CON_FC_MODE_SEE Then
	'【Fｼﾞｰﾛｸﾞｲﾝ】%>
		<tr>
			<td class="cell_header">
				企業名(R)
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idKigyoSelector" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"     value="<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>">
			</td>
		</tr>
	<% ElseIf apintFcMode = G_CON_FC_MODE_SER Then
	'【FCｻﾞｰﾛｸﾞｲﾝ】%>
		<tr>
			<td class="cell_header">
				企業名(E)
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idKigyoSelector" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="idKigyoSelector_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="idKigyoSelector_ValueType"     value="<% = G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>">
			</td>
		</tr>
	<% ElseIf apintFcMode = G_CON_FC_MODE_SVR Then
	'【SVRﾛｸﾞｲﾝ】%>
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
	<% Else %>
			<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngLogonKigyoCd %>">
	<%End If%>

	<%If apintWkComType <> CON_TENPO Then%>
		<tr>
			<td class="cell_header_search TenpoSearchAreaOpener">
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				<input type="hidden" class="LayerTop"  value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td class="cell_field" style="padding: 3px;" colspan="3">
				<select id="idTenpoSelector" class="sel_100per">
				</select>
				<input type="hidden" aspitignore="true" id="idTenpoSelector_InitValue"     value="0">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
				<input type="hidden" aspitignore="true" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
				
			</td>
		</tr>
	<%Else%>
		<input type="hidden" id="idTenpoSelector" name="selTenpoList" value="<%= aplngLogonTempoCd %>">
	<%End If%>
	<tr>
		<td class="cell_header">
			部署名
		</td>
		<td class="cell_field" colspan="3">
			<select id="idBushoSelector" class="sel_100per">
			</select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_InitValue"                 value="0">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagNoSelect"              value="1">
            <% If Not apblnOnlyKigyoBusho Then %>
			    <input type="hidden" aspitignore="true" id="idBushoSelector_IdTenpoSelect"             value="idTenpoSelector">
            <% End If %>
			<input type="hidden" aspitignore="true" id="idBushoSelector_IdKigyoSelect"             value="idKigyoSelector">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ShiborikomiKbn"  value="1">
			<input type="hidden" aspitignore="true" id="idBushoSelector_IdBushoNarrowArea"         value="idBushoNarrowArea">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ImgNarrow"                 value="imgNarrow">
			<input type="hidden" aspitignore="true" id="idBushoSelector_ImgAllDisp"                value="imgAllDisp">
			<input type="hidden" aspitignore="true" id="idBushoSelector_FlagManageBusho" />
			<input type="hidden" aspitignore="true" id="idBushoSelector_ValueType"                value="<%= G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
		</td>
	</tr>
	<tr>
		<td width="120px" class="cell_header">
			従業員区分
		</td>
		<td width="200px" class="cell_field">
			<div class="left">
				<label for="intJugyoinKbnMethod_<%=P_CON_SYAIN_SHITEI%>">
					<input type="radio" name="intJugyoinKbnMethod"
					 id="intJugyoinKbnMethod_<%=P_CON_SYAIN_SHITEI%>"
					 value="<%=P_CON_SYAIN_SHITEI%>"
					 <% = cfCompareToChecked(apintJugyoinKbnMethod, P_CON_SYAIN_SHITEI) %>
					 />社員
				</label>
				<label for="intJugyoinKbnMethod_<%=P_CON_PA_SHITEI%>">
					<input type="radio" name="intJugyoinKbnMethod"
					 id="intJugyoinKbnMethod_<%=P_CON_PA_SHITEI%>"
					 value="<%=P_CON_PA_SHITEI%>"
					 <% = cfCompareToChecked(apintJugyoinKbnMethod, P_CON_PA_SHITEI) %>
					 />PA
				</label>
				<label for="intJugyoinKbnMethod_<%=P_CON_ALL_SHITEI%>">
					<input type="radio" name="intJugyoinKbnMethod"
					 id="intJugyoinKbnMethod_<%=P_CON_ALL_SHITEI%>"
					 value="<%=P_CON_ALL_SHITEI%>"
					 <% = cfCompareToChecked(apintJugyoinKbnMethod, P_CON_ALL_SHITEI) %>
					 />全員
				</label>
			</div>
		</td>
		<td width="100px" class="cell_header_search JugyoinSearchAreaOpener_Param">
			従業員
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<%'従業員検索レイヤー用hidden項目 %>
			<input type="hidden" class="Id_Label"   value="idJyugyoinName">
			<input type="hidden" class="Id_Value"   value="txtJyugyoin">
			<%If CLng(apintFcMode) <> G_CON_FC_MODE_SVR Then%>
			<input type="hidden" class="Id_Kigyo"   value="idKigyoSelector">
			<%End If%>
			<input type="hidden" class="Id_Tenpo"   value="idTenpoSelector">
			<input type="hidden" class="Id_Busho"   value="idBushoSelector">
			<input type="hidden" class="Id_KijunDate" value="idKijunDate">
			<input type="hidden" class="LayerTop"            value="100">
			<input type="hidden" class="LayerLeft"           value="100">
		</td>
		<td width="213px" class="cell_field" style="padding: 3px;">
			<input type="text" id="txtJyugyoin" name="txtJyugyoin" class="txtNum8" maxlength="8">
			<input type="text" name="dummy" style="display:none;"> <!--Enter押下時、リロード防止のため-->
			<span id="idJyugyoinName"></span>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			シフト表示区分
		</td>
		<td class="cell_field" colspan="3">
			<div class="left">
				<label for="intShiftHyojiKbnMethod_<%=P_CON_SHIFTPATTERN_SHITEI%>">
					<input type="radio" name="intShiftHyojiKbnMethod"
					 id="intShiftHyojiKbnMethod_<%=P_CON_SHIFTPATTERN_SHITEI%>"
					 value="<%=P_CON_SHIFTPATTERN_SHITEI%>"
					 <% = cfCompareToChecked(apintShiftHyojiKbnMethod, P_CON_SHIFTPATTERN_SHITEI) %>
					 />シフトパターン略称表示
				</label>
				<label for="intShiftHyojiKbnMethod_<%=P_CON_TIME_SHITEI%>">
					<input type="radio" name="intShiftHyojiKbnMethod"
					 id="intShiftHyojiKbnMethod_<%=P_CON_TIME_SHITEI%>"
					 value="<%=P_CON_TIME_SHITEI%>"
					 <% = cfCompareToChecked(apintShiftHyojiKbnMethod, P_CON_TIME_SHITEI) %>
					 />時間表示
				</label>
			</div>
		</td>
	</tr>
	</tr>
		<tr>
		<td class="cell_header">
			表示内容
		</td>
		<td class="cell_field" colspan="3">
			<div class="left">
				<label for="intSyukeiHyoji_Busho">
					<input type="checkbox" name="intSyukeiHyoji_Busho"
					 id="intSyukeiHyoji_Busho" value="1"
					 />部署計
				</label>
				<label for="intSyukeiHyoji_Tenpo">
					<input type="checkbox" name="intSyukeiHyoji_Tenpo"
					 id="intSyukeiHyoji_Tenpo"	 value="1"
					 />店舗計
				</label>
			</div>
		</td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

    <%'帳票設定項目 %>
    <input type="hidden" id="hidPage" />
    <input type="hidden" id="hidDate" />
    <input type="hidden" id="hidTime" />
</td></tr></table>
</div>
</form>
<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 帳票出力用
'--------------------------------------------------
%>
<div id="divReport" class="nodisp">
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
If apintWkComType <> CON_TENPO Then
	'店舗検索レイヤー用
	Call csCreateTenpoSearchLayerHtml_Param(False)
End If

'従業員検索レイヤー用
Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)
End Sub
%>

<!-- ouen_View.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : ouen_View.asp
'*  機能概要    : 応援入力：給与連携パターン設定HTML
'*  備考        : 
'*  更新履歴    : Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*              : Rev 14.5.22  勤怠日付切替対応 by 高木
'*              : Rev 15.6.8   応援交通費対応colgroup廃止 by 田中
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.8   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************

Sub asCreateOuenHtml(ByVal vShoriMode)
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml
'*  機能概要    : 給与連携パターン設定の処理画面作成
'*  引数        : ByVal vShoriMode：1:初期表示,2:検索結果画面,3:登録結果画面
'*  備考        :
'*  更新履歴    : Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
Dim xMainCSS
	xMainCSS = TB_CSS


%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<% = xMainCSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_PATH %>">
<title><% = apstrTitle %></title>
</head>
<body>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
	<!--#INCLUDE FILE="../tbf010/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle">
	<!--#INCLUDE FILE="../tbf010/title.asp"-->
	</div>

</div>
<div class="divMain">
<%
	Call asCreateOuenHtmlMain(vShoriMode)
%>
</div>
<form action="default.asp" method="post" name="frmOuenInput" id="idFrmOuenInput" onsubmit="return false">
<div id="divOuenDetailArea" class="PopupWrapper">
</div>
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
	'共通使用div読込み用
	Call csCommonDivHtml()

	'店舗検索レイヤー用
	Call csCreateTenpoSearchHtml()
	'従業員検索レイヤー用
    Call csCreateJugyoinSearchLayerHtml_Param_151005(False, "idKigyoSelector", apblnOnlyKigyoBusho)
%>
</body>
<%'JavaScript関連全部%>
<%	Call asCreateOuenJavascript(vShoriMode) %>
</html>
<%
End Sub

Sub asCreateOuenHtmlMain(ByVal vShoriMode)
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml
'*  機能概要    : 給与連携パターン設定の処理画面メイン部作成
'*  引数        : ByVal vShoriMode：1:初期表示,2:検索結果画面,3:登録結果画面
'*  備考        :
'*  更新履歴    : Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*              : Rev 15.6.8   応援交通費対応colgroup廃止 by 田中
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.8   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 15.10.07 №15_035 店舗ごとに部署作成・時間表記対応 店舗選択なしの場合の部署管理単位対応 by 佐藤
'************************************************************************
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xIdx
	If vShoriMode = 3 Then
		Call asMake_MessageHtml_Height(apstrMessage, "300px")
	End if
	If vShoriMode = 1 Then
		If apstrMessage <> "" Then
			Call asMake_MessageHtml_Height(apstrMessage, "300px")
			Exit Sub
		End If
	End if
	If apOuenRcdCount > 0 Then
		' 現在ページ
		xPage = apOuenRcdNumber/apOuenMaxCount + 1
		' 総ページ数
		xPageMax = (apOuenRcdCount + apOuenMaxCount - 1) \ apOuenMaxCount
		If apOuenSearchResult = BUTTON_BACK Or apOuenSearchResult = BUTTON_BOTH Then
			xVisibleBtnPrev = "visible"
		Else
			xVisibleBtnPrev = "hidden"
		End If
		If apOuenSearchResult = BUTTON_NEXT Or apOuenSearchResult = BUTTON_BOTH Then
			xVisibleBtnNext = "visible"
		Else
			xVisibleBtnNext = "hidden"
		End If
	End If
%>
	<form action="default.asp" method="post" name="frmKensaku" id="idFrmKensaku" onsubmit="return false">
	<div id="divKensaku" class="divKensakuFrame clearfix">
		<table class="tbl_radius tbl_shadow tbl_border" width="100%">
		<tbody>
			<tr>
				<td width="90px" class="cell_header">表示件数</td>
				<td class="cell_field" style="white-space:nowrap">
					<select id="selDispMaxCnt" name="selDispMaxCnt" class="selNum2">
					<% For xIdx = 5 To 25 Step 5 %>
						<option value="<% = xIdx %>" <% = cfCompareToSelected(apintDispMaxCnt, xIdx) %>><% = xIdx %></option>
					<% Next %>
					</select>件
					<label for="chkOnlyError">
						<input type="checkbox" id="chkOnlyError" name="chkOnlyError" value="1" <% = cfCompareToChecked(apintOnlyError, 1) %> />
						エラーデータのみ表示
					</label>
                    <span id="idOuenErrArea"  style="display:none">
                        （応援先部署不明エラーデータ：
					    <label for="rdoInputOuenErr_1">
						    <input type="radio" id="rdoInputOuenErr_1" name="rdoInputOuenErr" value="1" <% = cfCompareToChecked(apintOuenError, 1) %>  />
						    含む
					    </label>
					    <label for="rdoInputOuenErr_2">
						    <input type="radio" id="rdoInputOuenErr_2" name="rdoInputOuenErr" value="2" <% = cfCompareToChecked(apintOuenError, 2) %>  />
						    含まない
					    </label>
                        ）
                    </span>
				</td>
			</tr>
			<tr>
				<td class="cell_header">検索条件</td>
				<td class="cell_field">
					<div id="idSearchJyokenArea">
					<label for="rdoSearchJyoken_1">
						<input type="radio" id="rdoSearchJyoken_1" name="rdoSearchJyoken" value="1" <% = cfCompareToChecked(apintSearchJyoken, 1) %> />
						月度
					</label>
					<label for="rdoSearchJyoken_2">
						<input type="radio" id="rdoSearchJyoken_2" name="rdoSearchJyoken" value="2" <% = cfCompareToChecked(apintSearchJyoken, 2) %> />
						日付
					</label>
					</div>
				</td>
			</tr>
			<tr>
				<td class="cell_header">対象期間</td>
				<td class="cell_field">
					<div id="idTargetKikanArea">
					<% If Trim(CStr(Session("ComType"))) = "1" Then %>
					<input type="text" id="selYear" name="selYear" class="txtNum4" maxlength="4" value="<% = apstrYear %>"  onchange="asjChangeKikan()">年
					<% Else %>
					<select id="selYear" name="selYear" class="selNum4" onchange="asjChangeKikan()">
						<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, apstrYear, NULL) %>
					</select>
					年
					<% End If %>
					<select id="selMonth" name="selMonth" class="selNum2" onchange="asjChangeKikan()">
						<% Call csMakeNumberList(1, 12, 2, apstrMonth, NULL) %>
					</select>
					<span id="idLabelMonth">月</span>
					<span id="idTargetKikanArea_Day">
						<select id="selDay" name="selDay" class="selNum2" onchange="asjChangeKikan()">
							<% Call csMakeNumberList(1, 31, 2, apstrDay, NULL) %>
						</select>
						日<span id="idWeekDay"></span>
						<img id="idCalender" src="<% = G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('selYear', 'selMonth', 'selDay', '対象期間', '', asjChangeKikan, '<%=Year(Now)-2%>', '<%=Year(Now)+1%>', 100, 180);" />
					</span>

                    <span id="idTargetKikanArea_To">
					    ～
                        <% If Trim(CStr(Session("ComType"))) = "1" Then %>
					    <input type="text" id="selYear_To" name="selYear_To" class="txtNum4" maxlength="4" value="<% = apstrYear %>"  onchange="asjChangeKikan()">年
					    <% Else %>
					    <select id="selYear_To" name="selYear_To" class="selNum4" onchange="asjChangeKikan_To()">
						    <% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, apstrYear_To, NULL) %>
					    </select>
					    年
					    <% End If %>
					    <select id="selMonth_To" name="selMonth_To" class="selNum2" onchange="asjChangeKikan_To()">
						    <% Call csMakeNumberList(1, 12, 2, apstrMonth_To, NULL) %>
					    </select>
					    月
					    <select id="selDay_To" name="selDay_To" class="selNum2" onchange="asjChangeKikan_To()">
						    <% Call csMakeNumberList(1, 31, 2, apstrDay_To, NULL) %>
					    </select>
					    日<span id="idWeekDay_To"></span>
					    <img id="idCalender_To" src="<% = G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します" onclick="csSetCalender('selYear_To', 'selMonth_To', 'selDay_To', '対象期間To', '', asjChangeKikan_To, '<%=Year(Now)-2%>', '<%=Year(Now)+1%>', 100, 180);" />
                    </span>
					</div>
				</td>
			</tr>
		<%	If apintFcMode = 1 Then %>
			<tr>
				<td class="cell_header">企業名(R)</td>
				<td class="cell_field">
					<select id="idKigyoSelector" name="selKigyo" class="sel_100per">
					</select>
					<%'企業セレクト用hidden項目 %>
					<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<% = apstrKigyo %>">
					<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
				</td>
			</tr>
		<%	End If %>
			<tr>
				<td class="cell_header">入力店舗</td>
				<td class="cell_field">
					<label for="rdoInputTenpo_1">
						<input type="radio" id="rdoInputTenpo_1" name="rdoInputTenpo" value="1" <% = cfCompareToChecked(apintInputTenpo, 1) %> />
						応援元
					</label>
					<label for="rdoInputTenpo_2">
						<input type="radio" id="rdoInputTenpo_2" name="rdoInputTenpo" value="2" <% = cfCompareToChecked(apintInputTenpo, 2) %> />
						応援先
					</label>
				</td>
			</tr>
		<% If Not(Trim(CStr(Session("wk_ComType"))) = CON_TENPO) Then %>
			<tr>
				<td class="cell_header_search TenpoSearchAreaOpener">
					店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td class="cell_field">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
					</select>
					<%'店舗セレクト用hidden項目 %>
					<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<% = apstrTenpo %>">

                    <%'-------部署名※部署管理設定値取得用Dummy項目------- %>
			        <select id="idBushoSelectorDummy" name="selBusyo" style="display:none"></select>
		            <input type="hidden" id="idBushoSelectorDummy_FlagNoSelect"  value="1">
		            <input type="hidden" id="idBushoSelectorDummy_ValueType"     value="0">
		            <input type="hidden" id="idBushoSelectorDummy_IdKigyoSelect" value="idKigyoSelector">

		            <input type="hidden" aspitignore="true" id="idBushoSelectorDummy_IdTenpoSelect"     value="idTenpoSelector">
                    <input type="hidden" id="idBushoSelectorDummy_FlagManageBusho"   name="idBushoSelectorDummy_FlagManageBusho">
                    <input type="hidden" aspitignore="true" id="idBushoSelectorDummy_ShiborikomiKbn"    value="1">
				    <%'-------部署名※部署管理設定値取得用Dummy項目------- %>
                </td>
			</tr>
		<% End If %>
			<tr>
				<td class="cell_header">従業員</td>
				<td class="cell_field">
					<div id="idShowShainKbnArea">
					<label for="rdoShowShainKbn_0">
						<input type="radio" id="rdoShowShainKbn_0" name="rdoShowShainKbn" value="0" <% = cfCompareToChecked(apintShowShainKbn, 0) %> />
						社員
					</label>
					<label for="rdoShowShainKbn_1">
						<input type="radio" id="rdoShowShainKbn_1" name="rdoShowShainKbn" value="1" <% = cfCompareToChecked(apintShowShainKbn, 1) %> />
						PA
					</label>
					<label for="rdoShowShainKbn_9">
						<input type="radio" id="rdoShowShainKbn_9" name="rdoShowShainKbn" value="9" <% = cfCompareToChecked(apintShowShainKbn, 9) %> />
						全員
					</label>
					</div>
				</td>
			</tr>
			<tr>
				<td class="cell_header_search JugyoinSearchAreaOpener_Param">
					従業員名
					<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
					<%'従業員検索レイヤー用hidden項目 %>
					<input type="hidden" class="Id_Label"	value="idJyugyoinName">
					<input type="hidden" class="Id_Value"	value="txtJyugyoin">
					<input type="hidden" class="Id_Kigyo"	value="idKigyoSelector">
					<input type="hidden" class="Id_Tenpo"	value="idTenpoSelector">
					<input type="hidden" class="LayerTop"	value="100">
					<input type="hidden" class="LayerLeft"	value="100">
				</td>
				<td class="cell_field">
					<input type="text" id="txtJyugyoin" name="txtJyugyoin" maxlength="8" class="txtNum8" value="<% = apstrJyugyoin %>" />
					<span id="idJyugyoinName"></span>
				</td>
			</tr>
			<tr>
				<td class="cell_header">表示</td>
				<td class="cell_field">
					<label for="rdoSortOrder_1">
						<input type="radio" id="rdoSortOrder_1" name="rdoSortOrder" value="1" <% = cfCompareToChecked(apintSortOrder, 1) %> />
						日付順
					</label>
					<label for="rdoSortOrder_2">
						<input type="radio" id="rdoSortOrder_2" name="rdoSortOrder" value="2" <% = cfCompareToChecked(apintSortOrder, 2) %> />
						従業員順
					</label>
				</td>
			</tr>
		</tbody>
		</table>
	<%	If Not(apintFcMode = 1) Then %>
		<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<% = Session("wk_ComCd") %>">
	<%	End If %>
	<% If Trim(CStr(Session("wk_ComType"))) = CON_TENPO Then %>
		<input type="hidden" name="selTenpo" value="<% = Session("wk_BrcCd") %>">
		<select id="idTenpoSelector" class="nodisp">
		</select>
		<input type="hidden" id="idSelect_Tenpo_InitValue" value="<% = cfGetLogonTenpoIndex(0, Session("wk_ComCd"), Session("wk_BrcCd"), Session("LogonID"), True) %>">
	
        <%'-------部署名※部署管理設定値取得用Dummy項目------- %>
		<select id="idBushoSelectorDummy" name="selBusyo" style="display:none"></select>
		<input type="hidden" id="idBushoSelectorDummy_FlagNoSelect"  value="1">
		<input type="hidden" id="idBushoSelectorDummy_ValueType"     value="0">
		<input type="hidden" id="idBushoSelectorDummy_IdKigyoSelect" value="idKigyoSelector">

		<input type="hidden" aspitignore="true" id="idBushoSelectorDummy_IdTenpoSelect"       value="idTenpoSelector">
        <input type="hidden" id="idBushoSelectorDummy_FlagManageBusho" name="idBushoSelectorDummy_FlagManageBusho">
        <input type="hidden" aspitignore="true" id="idBushoSelectorDummy_ShiborikomiKbn"          value="1">

		<%'-------部署名※部署管理設定値取得用Dummy項目------- %>        
        
        <% End If %>
		
		<%'リセットボタン%>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" class="img_button" onclick="asjReset();" style="margin-top:5px; float:right;" />
	</div>
	<%'hidden項目%>
	<input type="hidden" name="hidShoriMode" value="2">
	<input type="hidden" name="hidPageHoukou" value="0">
	<input type="hidden" id="hidDefDateY" value="<% = apstrDefDateY %>">
	<input type="hidden" id="hidDefDateM" value="<% = apstrDefDateM %>">
	<input type="hidden" id="hidDefDateD" value="<% = apstrDefDateD %>">
	<input type="hidden" id="hidDefGatsudoY" value="<% = apstrDefGatsudoY %>">
	<input type="hidden" id="hidDefGatsudoM" value="<% = apstrDefGatsudoM %>">
	<input type="hidden" id="hidShimeDay" value="<% = apstrShimeDay %>">
	<input type="hidden" id="hidGatsudoFlg" value="<% = apintGatsudoFlg %>">
	<input type="hidden" id="hidJyugyoinDefaultYear">
	<input type="hidden" id="hidJyugyoinDefaultMonth">
	<input type="hidden" id="hidJyugyoinDefaultDay">

	<input type="hidden" id="hidOnlyKigyoBusho" value="<% = apblnOnlyKigyoBusho %>">
	
	<input type="hidden"  id="hidDate"  value="<%=apstrDefaultDay%>">	<!-- Rev 14.5.22 勤怠日付切替対応 add 高木 -->
		
	<%'共通セレクトボックス用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("wk_ComCd") %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonId") %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku">
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Tenpo_LayerTop"     value="100">
	<input type="hidden" id="idSearch_Tenpo_LayerLeft"    value="100">
	<%'従業員検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSearch_Jyugyoin_LayerTop"  value="100">
	<input type="hidden" id="idSearch_Jyugyoin_LayerLeft" value="100">
	<input type="hidden" id="idSearch_JyugyoinValueFieldId"  value="txtJyugyoin">
	<input type="hidden" id="idSearch_JyugyoinNameFieldId" value="idJyugyoinName">
	<input type="hidden" id="idSearch_JyugyoinDefaultYearFieldId" value="hidJyugyoinDefaultYear">
	<input type="hidden" id="idSearch_JyugyoinDefaultMonthFieldId" value="hidJyugyoinDefaultMonth">
	<input type="hidden" id="idSearch_JyugyoinDefaultDayFieldId" value="hidJyugyoinDefaultDay">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
	</form>

	<form action="default.asp" method="post" name="frmMeisai" id="idFrmMeisai" onsubmit="return false">
	<div id="divMeisai">
		<%
		If apstrMessage <> "" Then
			Call asMake_MessageHtml_Height(apstrMessage, "300px")
		Else
		If apOuenRcdCount > 0 Then
		%>
		<table>
		<tr>
			<td class="cell_error" width="15px" ></td>
            <td width="90px">エラーデータ</td>
            <% If Not apblnOnlyKigyoBusho Then %>
		        <td class="cell_bushoerr" width="15px"></td>
                <td width="200px">応援先部署不明エラーデータ</td>
            <% End If %>
		</tr>
        </table>
        <table>
		<tr>
			<td width="160px">&nbsp</td>
			<td width="95px" class="cell_center">
				<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="imgBtnPrev" alt="前のデータ" class="img_button"
				 onclick="asjMovePrevPage();" style="visibility:<% = xVisibleBtnPrev %>;" />
			</td>
			<td width="10px">&nbsp</td>
			<td width="300px" class="cell_center">
				<table class="tbl_radius tbl_shadow tbl_border" width="100%">
				<tr>
					<td class="cell_header cell_center" style="white-space:nowrap">
						件数：<% = apOuenRcdCount %>件
						（
						<select size="1" id="selPage" onchange="asjMovePage(this.value)" class="selNum2">
							<%	For xIdx = 1 To xPageMax %>
							<option value="<% = xIdx %>" <% If xIdx = xPage Then Response.Write "selected" %>><% = xIdx %></option>
							<%	Next %>
						</select>
						／<% = xPageMax %>ページ）
					</td>
				</tr>
				</table>
			</td>
			<td width="10px">&nbsp</td>
			<td width="95px" class="cell_center">
				<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="imgSearchShainNext" alt="次のデータ" class="img_button"
				 onclick="asjMoveNextPage();" style="visibility:<% = xVisibleBtnNext %>;" />
			</td>
			<td width="160px">&nbsp</td>
		</tr>
		</table>
		<table class="tbl_radius tbl_shadow tbl_border" width="900px">
		<tbody>
			<tr>
				<td class="cell_header cell_center" nowrap>日付</td>
				<td class="cell_header cell_center" nowrap>曜日</td>
				<td class="cell_header cell_center" nowrap>従業員名</td>
				<td class="cell_header cell_center" nowrap>応援元店舗名</td>
				<td class="cell_header cell_center" nowrap>応援先店舗名</td>
				<td class="cell_header cell_center" nowrap>応援先部署名</td>
				<td width="65px" class="cell_header cell_center" nowrap>開始時刻</td>
				<td width="65px" class="cell_header cell_center" nowrap>終了時刻</td>
				<td width="65px" class="cell_header cell_center" nowrap>応援時間</td>
			</tr>
			<%
				Dim xCellClass
				For xIdx = 0 To UBound(apOuenListTbl, 2)
                    '実労働時間
					If apOuenListTbl(12, xIdx) > 0 Then
                        '部署管理単位
                        If (Clng(apOuenListTbl(18, xIdx)) = P_CON_BUSHO_MANAGE_FLAG_KIGYO) Then
                        '企業単位
                            xCellClass = "cell_field"
                        Else    
                        '店舗単位
                            'M_店舗部署設定.部署CD
                            If Not IsNull(apOuenListTbl(17, xIdx)) Then
						        xCellClass = "cell_field"
                            Else
                                '応援先部署不明エラーデータ
                                xCellClass = "cell_bushoerr"
                            End If                
                        End If
					Else
                        '応援エラー
						xCellClass = "cell_field cell_error"
					End If
			%>
			<tr>
				<td class="<% = xCellClass %> cell_center" onclick="afShowPopupDetail(<% = xIdx %>);" nowrap>
					<input type="hidden" id="hidKigyoCd_<% = xIdx %>" value="<% = apOuenListTbl(0, xIdx) %>" />
					<input type="hidden" id="hidShainCd_<% = xIdx %>" value="<% = apOuenListTbl(1, xIdx) %>" />
					<input type="hidden" id="hidNengappi_<% = xIdx %>" value="<% = apOuenListTbl(2, xIdx) %>" />
					<input type="hidden" id="hidOuenTimeFrom_<% = xIdx %>" value="<% = apOuenListTbl(3, xIdx) %>" />
					<input type="hidden" id="hidOuenTimeTo_<% = xIdx %>" value="<% = apOuenListTbl(4, xIdx) %>" />
					<input type="hidden" id="hidShainKbn_<% = xIdx %>" value="<% = apOuenListTbl(13, xIdx) %>" />
					<span class="forLinkText"><% = apOuenListTbl(5, xIdx) %></span>
				</td>
				<td class="<% = xCellClass %> cell_center" nowrap><span class="<% = apOuenListTbl(6, xIdx) %>"><% = apOuenListTbl(7, xIdx) %></span></td>
				<td class="<% = xCellClass %> cell_left" nowrap><% = apOuenListTbl(8, xIdx) %></td>
				<td class="<% = xCellClass %> cell_left" nowrap><% = apOuenListTbl(9, xIdx) %></td>
				<td class="<% = xCellClass %> cell_left" nowrap><% = apOuenListTbl(10, xIdx) %></td>
				<td class="<% = xCellClass %> cell_left" nowrap><% = apOuenListTbl(11, xIdx) %></td>
				<td class="<% = xCellClass %> cell_center" nowrap><% = apOuenListTbl(3, xIdx) %></td>
				<td class="<% = xCellClass %> cell_center" nowrap><% = apOuenListTbl(4, xIdx) %></td>
				<td class="<% = xCellClass %> cell_center" nowrap>
                     <%
                    If (Clng(apOuenListTbl(16, xIdx)) = P_CON_TIMEDISP_10) Then
                    '10進表示%> 
                        <% = FormatNumber(apOuenListTbl(12, xIdx), 2, -1, 0, -1) %>
                    <%
                    Else
                    '60進表示%>
                        <%=cfConvertDecimalToSexagesimal(apOuenListTbl(12, xIdx))%>
                    <%
                    End If
                    %>                   
				</td>
			</tr>
			<%	Next %>
		</tbody>
		</table>
		<%
				End If
			End If
		%>
	</div>
	<%'hidden項目%>
	<input type="hidden" name="hidShoriMode" value="2">
	<input type="hidden" name="hidPageHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="<% = apOuenRcdNumber %>">
	<input type="hidden" name="hidDispMaxCnt" value="<% = apOuenMaxCount %>">
	<input type="hidden" name="selDispMaxCnt" value="<% = apintDispMaxCnt %>">
	<input type="hidden" name="chkOnlyError" value="<% = apintOnlyError %>">
	<input type="hidden" name="rdoSearchJyoken" value="<% = apintSearchJyoken %>">
	<input type="hidden" name="selYear" value="<% = apstrYear %>">
	<input type="hidden" name="selMonth" value="<% = apstrMonth %>">
	<input type="hidden" name="selDay" value="<% = apstrDay %>">

    <input type="hidden" name="selYear_To" value="<% = apstrYear_To %>">
	<input type="hidden" name="selMonth_To" value="<% = apstrMonth_To %>">
	<input type="hidden" name="selDay_To" value="<% = apstrDay_To %>">

	<input type="hidden" name="selKigyo" value="<% = apstrKigyo %>">
	<input type="hidden" name="rdoInputTenpo" value="<% = apintInputTenpo %>">
	<input type="hidden" name="selTenpo" value="<% = apstrTenpo %>">
	<input type="hidden" name="rdoShowShainKbn" value="<% = apintShowShainKbn %>">
	<input type="hidden" name="txtJyugyoin" value="<% = apstrJyugyoin %>">
	<input type="hidden" name="rdoSortOrder" value="<% = apintSortOrder %>">
    <input type="hidden" name="rdoInputOuenErr" value="<% = apintOuenError %>">
    <input type="hidden" name="idBushoSelectorDummy_FlagManageBusho" value="<% = apintFlagManageBusho %>">
    <input type="hidden" name="hidOnlyKigyoBusho" value="<% = apblnOnlyKigyoBusho %>">

	<%
	'セッションチェック用hidden項目     

	Call csSessionCheck_hiddenHtml()
	%>

	</form>
<%
End Sub
%>
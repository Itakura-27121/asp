<!-- sub_search_shain_search -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: sub_search_shain_search.asp
'*	版数			: 001
'*	機能概要		: 従業員検索画面の検索画面を作成
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
<form id="frmSearchShain" name="frmSearchShain">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">従業員検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
		<div style="clear:both;"></div>
	</div>
	<table width="610px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td class="sub_cell_header" valign="middle">
			<table width="100%" style="color: white; text-align: center;">
			<tr>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td width="97px" class="common_search_cell_title">
					&nbsp;
				</td>
				<td class="common_search_cell_title">
					検　索　条　件
				</td>
				<td width="97px" class="common_search_cell_title">
					<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" id="imgSearchShainSearchAgain" alt="戻る" class="img_nodisp img_button"
					 onclick="asjSearchShain_ShowCondition();" />
				</td>
				<td width="20px" class="common_search_cell_title">
					&nbsp;
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<div id="search_shain_div_search_condition_tbl">
	<table width="610px" class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin">
	<tr>
		<td width="60px" class="sub_cell_header" nowrap>表示件数</td>
		<td width="44px" class="sub_cell_field" nowrap>
			<select id="selSearchShain_DispMaxCnt" name="selSearchShain_DispMaxCnt" style="width:100%;">
			    <option value="5"  <% If apstrSearchDispMaxCnt = "5" Then %> selected  <% End If %>>5</option>
			    <option value="10" <% If apstrSearchDispMaxCnt = "10" Then %> selected <% End If %>>10</option>
			    <option value="15" <% If apstrSearchDispMaxCnt = "15" Then %> selected <% End If %>>15</option>
			    <option value="20" <% If apstrSearchDispMaxCnt = "20" Then %> selected <% End If %>>20</option>
			    <option value="25" <% If apstrSearchDispMaxCnt = "25" Then %> selected <% End If %>>25</option>
			</select>
		</td>
		<td width="44px" class="sub_cell_header" nowrap>表示順</td>
		<td class="sub_cell_field" nowrap>
			<input type="radio" name="rdoSearchShain_SortOrder" id="rdoSearchShain_SortOrder_1" value="1"
				   <% If apstrSearchSortOrder = "1" Then %> checked <% End If %>>
			<label for="rdoSearchShain_SortOrder_1">店舗CD</label>
			<input type="radio" name="rdoSearchShain_SortOrder" id="rdoSearchShain_SortOrder_2" value="2"
				   <% If apstrSearchSortOrder = "2" Then %> checked <% End If %>>
			<label for="rdoSearchShain_SortOrder_2">従業員CD</label>
			<input type="radio" name="rdoSearchShain_SortOrder" id="rdoSearchShain_SortOrder_3" value="3"
				   <% If apstrSearchSortOrder = "3" Then %> checked <% End If %>>
			<label for="rdoSearchShain_SortOrder_3">入社日</label>
		</td>
	</tr>
	<%	If afIsTMF611() Then %>
	<tr>
		<td class="sub_cell_header" nowrap>企業名(R)</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<select id="idKigyoSelector" name="idKigyoSelector" align="center"style="width:100%" onchange="asjChangeSearchKigyoList();">
				<%	If apstrSearchSelKigyoCd = "" Then
						Call csMakeList(apKigyoTbl_S, 0, 1, Null, False, apKigyoCnt + 1) 
					Else
						Call csMakeList(apKigyoTbl_S, 0, 1, apstrSearchSelKigyoCd, False, apKigyoCnt + 1) 
					End If
				%>
			</select>
		</td>
	</tr>
	<%	Else   %>
		<input  type="hidden" id="idKigyoSelector" name="idKigyoSelector" value="<%=agstrKigyoCd%>">
	<%	End If %>
	<%	If apintTenpoKbn = 1 Then %>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpenerSecond" nowrap>
            店舗名
            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
            <input type="hidden" class="Id_SelectBox" value="selTenpoList"  />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<select size="6" id="selTenpoList" name="selTenpoList"  align="center"style="width:100%">
				<option value="NOSELECT" <% If apstrSearchSelTenpoCd = "NOSELECT" Then %> selected <% End If %>>選択なし(全員) </option>
				<option value="NOSELECT2" <% If apstrSearchSelTenpoCd = "NOSELECT2" Then %> selected <% End If %>>選択なし(社員) </option>
			<%
				If Not(afIsTMF611()) Then
					If apTenpoCnt > 0 Then
						For xIdx = LBound(apTenpoTbl, 2) To UBound(apTenpoTbl, 2)
							If CStr(apstrSearchSelTenpoCd) = CStr(apTenpoTbl(0,xIdx)) Then
								Response.Write "<option value=""" & apTenpoTbl(0,xIdx) & """ selected>" & apTenpoTbl(1,xIdx) & "</option>" & vbCrLf
							Else
								Response.Write "<option value=""" & apTenpoTbl(0,xIdx) & """ >" & apTenpoTbl(1,xIdx) & "</option>" & vbCrLf
							End If
						Next
					End If
				End If
			%>
			</select>
            <input type="hidden" id="selTenpoList_IdKigyoSelect"   name="Select_Tenpo_IdKigyoSelect" value="idKigyoSelector">
		</td>
	</tr>
	<%	Else %>
    <input type="hidden" id="selTenpoList" name="selTenpoList" value="<%=SESSION("WK_BrcCD")%>">
	<%	End If %>
    <tr>
		<td width="100px" class="cell_header">
            部署名
		</td>
		<td class="cell_field" colspan="3" nowrap>
			<select id="selBushoList" name="selBusyo" style="width:100%" multiple size="6"></select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" id="selBushoList_InitValue" value="<%= 0 %>" aspitignore="true">
			<input type="hidden" id="selBushoList_FlagNoSelect" name="Select_Busho_FlagNoSelect" value="1" aspitignore="true">
            <input type="hidden" id="selBushoList_ValueType" value="<% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>">
            <input type="hidden" id="selBushoList_FlagManageBusho" name="Select_Busho_FlagManageBusho">
            <input type="hidden" id="selBushoList_ShiborikomiKbn"  name="Select_Busho_ShiborikomiKbn">
            <% If afIsTMF611() Then %>
                <input type="hidden" id="selBushoList_IdKigyoSelect"   name="Select_Busho_IdKigyoSelect" value="idKigyoSelector">
            <% End If %>
            <input type="hidden" id="selBushoList_IdTenpoSelect"   name="Select_Busho_IdTenpoSelect" value="selTenpoList">
            <input type="hidden" id="selBushoList_SearchInitFlg" value="1">
            <input type="hidden" id="selBushoList_SearchInitValue" value="<% = apstrSearchSelBushoCd %>">
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>従業員CD</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="text" id="txtSearchShain_CodeFrom" name="txtSearchShain_CodeFrom" class="txtNum8" maxlength="8" 
				   value="<%=apstrSearchShainCdFrom%>" />
			～
			<input type="text" id="txtSearchShain_CodeTo" name="txtSearchShain_CodeTo" class="txtNum8 txtDisabled" maxlength="8" 
			       value="<%=apstrSearchShainCdTo%>" disabled />
			
			<input type="radio" name="rdoSearchShain_CodeType" id="rdoSearchShain_CodeType_0" value="0" onclick="asjOnChangeCodeType(0)" 
				   <% If apstrSearchCdType = "0" Then %> checked <% End If %>>
			<label for="rdoSearchShain_CodeType_0">値指定</label>
			<input type="radio" name="rdoSearchShain_CodeType" id="rdoSearchShain_CodeType_1" value="1" onclick="asjOnChangeCodeType(1)"
				   <% If apstrSearchCdType = "1" Then %> checked <% End If %>>
			<label for="rdoSearchShain_CodeType_1">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>氏　名</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="text" id="txtSearchShain_Name" name="txtSearchShain_Name" value="<%=apstrSearchShainNm%>"
			style="width:200px;" maxlength="20" />
			
			<input type="radio" name="rdoSearchShain_NameType" id="rdoSearchShain_NameType_0" value="0"
				   <% If apstrSearchNmType = "0" Then %> checked <% End If %>>
			<label for="rdoSearchShain_NameType_0">部分一致</label>
			<input type="radio" name="rdoSearchShain_NameType" id="rdoSearchShain_NameType_1" value="1"
				   <% If apstrSearchNmType = "1" Then %> checked <% End If %>>
			<label for="rdoSearchShain_NameType_1">完全一致</label>
			<input type="radio" name="rdoSearchShain_NameType" id="rdoSearchShain_NameType_2" value="2"
				   <% If apstrSearchNmType = "2" Then %> checked <% End If %>>
			<label for="rdoSearchShain_NameType_2">前方一致</label>
			<input type="radio" name="rdoSearchShain_NameType" id="rdoSearchShain_NameType_3" value="3"
				   <% If apstrSearchNmType = "3" Then %> checked <% End If %>>
			<label for="rdoSearchShain_NameType_3">後方一致</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="3">管理区分</td>
		<td class="cell_field" colspan="3" style="padding:3px;">
			<select id="idKanriKubunSelector" name="selKanriKbn" class="sel_100per"></select>
			<input type="hidden" id="idFcTenpoSelect_KanriKubunInitialValue" value="<% = apstrSearchKanriKubun %>">
			<select id="idKanriKubunSelector_tmp" class="nodisp"></select>
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3" style="padding:3px;">
			<select id="idKanriKubunSelector2" name="selKanriKbn2" class="sel_100per"></select>
			<input type="hidden" id="idFcTenpoSelect_KanriKubun2InitialValue" value="<% = apstrSearchKanriKubun2 %>">
		</td>
	</tr>
	<tr>
		<td class="cell_field" colspan="3" style="padding:3px;">
			<select id="idKanriKubunSelector3" name="selKanriKbn3" class="sel_100per"></select>
			<input type="hidden" id="idFcTenpoSelect_KanriKubun3InitialValue" value="<% = apstrSearchKanriKubun3 %>">
		</td>
	</tr>
	<tr>
		<td class="sub_cell_header" nowrap>退職者</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="radio" name="rdoSearchShain_Retire" id="rdoSearchShain_Retire_0" value="0"
				   <% If apstrSearchRetire = "0" Then %> checked <% End If %>>
			<label for="rdoSearchShain_Retire_0">表示</label>
			<input type="radio" name="rdoSearchShain_Retire" id="rdoSearchShain_Retire_1" value="1"
				   <% If apstrSearchRetire = "1" Then %> checked <% End If %>>
			<label for="rdoSearchShain_Retire_1">非表示</label>
		</td>
	</tr>
	<%	If apintTenpoKbn = 1 And apintShoninKbn = 1 Then %>
	<tr>
		<td class="sub_cell_header" nowrap>承認結果</td>
		<td class="sub_cell_field" colspan="3" nowrap>
			<input type="radio" name="rdoSearchShain_Shonin" id="rdoSearchShain_Shonin_1" value="1"
				   <% If apstrSearchShonin = "1" Then %> checked <% End If %>>
			<label for="rdoSearchShain_Shonin_1">未承認のみ</label>
			<input type="radio" name="rdoSearchShain_Shonin" id="rdoSearchShain_Shonin_2" value="2"
				   <% If apstrSearchShonin = "2" Then %> checked <% End If %>>
			<label for="rdoSearchShain_Shonin_2">承認のみ</label>
			<input type="radio" name="rdoSearchShain_Shonin" id="rdoSearchShain_Shonin_3" value="3"
				   <% If apstrSearchShonin = "3" Then %> checked <% End If %>>
			<label for="rdoSearchShain_Shonin_3">全員</label>
		</td>
	</tr>
	<%	End If %>
	<tr>
		<td class="cell_header" rowspan="2" id="lblHyojijyoken">表示条件<br/>（外国人）</td>
		<td class="cell_field" colspan="3" style="padding:3px;">
			外国人の必要書類の有効期間設定による表示
			<input type="radio" id="rdoGaikokujinYukokikanSettei_2" name="rdoGaikokujinYukokikanSettei" value="2">
			</input><label for="rdoGaikokujinYukokikanSettei_2">登録あり</label>
			<input type="radio" id="rdoGaikokujinYukokikanSettei_1" name="rdoGaikokujinYukokikanSettei" value="1">
			</input><label for="rdoGaikokujinYukokikanSettei_1">登録なし</label>
			<input type="radio" id="rdoGaikokujinYukokikanSettei_0" name="rdoGaikokujinYukokikanSettei" value="0" checked onchange="asDispYukokigenText();">
			</input><label for="rdoGaikokujinYukokikanSettei_0">全員</label>
		</td>
	</tr>
	<tr id="divYukokigenTextArea">
		<td colspan="3">
			<div><table width="100%" style="margin:-2px;width=102%;">
			<tr><td class="cell_field" >
			<span>就労における必要書類の有効期限が
			<input id="txtYukokigen_Year" class="txtNum4 Yukokigen" maxLength="4" name="txtYukokigen_Year" value="<%=apstrSearchYukokigenYear%>" >年
			<select id="txtYukokigen_Month" class="txtNum2 Yukokigen" name="txtYukokigen_Month"  >
				<% Call csMakeNumberList(1, 12, 2, apstrSearchYukokigenMonth, "") %>
			</select>月
			<select id="txtYukokigen_Day" class="txtNum2 Yukokigen" name="txtYukokigen_Day"  >
				<% Call csMakeNumberList(1, 31, 2, apstrSearchYukokigenDay, "") %>
			</select>日
			<span id="Yukokigen_Weekname" style="width:25px;"></span>
			<img onclick="csSetCalender('txtYukokigen_Year', 'txtYukokigen_Month', 'txtYukokigen_Day', '有効期限', null, cfYukokigenChange , null, null, 300, 300)" 
				id="imgCalenderYukokigen" class="img_button" alt=有効期限 src="../../../food/common_t/images/calender/calender.gif">
			</span><br/>
			<span style="height:20px;vertical-align:middle;">時点で切れている従業員を表示する</span>
			</td></tr>
			</table></div>
		</td>
	</tr>
	</table>
	<%'ボタン%>
	<div id="search_shain_divButtonBlock" style="width: 95%; margin-top:10px;">
		<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSubSearch" alt="検索" class="img_right img_button"
		 onclick="asjSearchShain_Begin(0, 0, 1);" />
		<img src="<% = G_CON_IMG_BTN_SUB_CLEAR %>" id="imgSubClear" alt="クリア" class="img_right img_button"
		 onclick="asjSearchShain_Clear();" />
	</div>
	</div>
	<%'明細部%>
	<div id="search_shain_divMeisaiBlock" style="margin-top:10px;">
	</div>
	<div id="search_shain_divWait" style="position:absolute; top: 250px; left: 300px; display:none;">
		<table>
		<tr>
			<td>
				<table class="tbl_radius tbl_border" align="center">
				<tr>
					<td style="padding:10px; background: white;">
						<img src="<%= G_CON_IMG_ICON_AJAX_WAIT%>" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>        
	</div>

    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
    <input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= agintDefault_FcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= agstrDefault_KitenDay %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 9 %>" />
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="frmSearchShain">
    <input type="hidden" id="hidSearchFcMode"              name="hidSearchFcMode"         value="<%=agintDefault_FcMode%>" />
	<input type="hidden" id="hidSearchLogonKigyoCd"        name="hidSearchLogonKigyoCd"   value="<%=aplngLogonKigyoCd%>" />
	<input type="hidden" id="hidSearchLogonUserId"         name="hidSearchLogonUserId"    value="<%=apstrLogonUserId%>" />
	<input type="hidden" id="hidSearchDebugMode"           name="hidSearchDebugMode"      value="<%=agblnDegugMode%>" />
</form>
<!-- meisai_html.asp -->

<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*			    : Rev 15.1.30 検索条件の追加(廃棄一覧からの遷移時) by 末永
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'************************************************************************
	Dim xIdx
	Dim xYear
	Dim xMonth
	Dim xDay
    Dim xshokiTenpo
    Dim xshokiBumon
    Dim xColspan
    
    Dim xStrMenuCdListCsv
    
    '入力からの遷移の際にﾒﾆｭｰCDﾘｽﾄを取得した配列に対して、csv形式の文字列にする
    xStrMenuCdListCsv = ""
    If( apintMenuListCnt > 0 )Then
    	xStrMenuCdListCsv = CStr(aparrMenuListTbl(0,0))
    	For xIdx = 1 to apintMenuListCnt - 1
    		xStrMenuCdListCsv = xStrMenuCdListCsv & "," & CStr(aparrMenuListTbl(0,xIdx))
    	Next
    End If
    
    if apintDefault_ShoriMode = P_CON_SHORI_MODE_SEARCH then
        xshokiTenpo = apintTenpoIndex
        xshokiBumon = Request("Bumon")
    else
        xshokiTenpo = 0
        xshokiBumon = 0
    end if
    xYear	= Year(apstrStartUpDateTime)
    xMonth	= Month(apstrStartUpDateTime)
    xDay	= Day(apstrStartUpDateTime)
    xColspan = 3
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="divJyoken" class="divKensakuFrame" style="height:auto; width:850px">
<form name="frmKensaku" id="idFrmKensaku">

	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<tr>
		<td class="cell_header" align="center" colspan="4">
			廃棄情報
		</td>
	</tr>
	<tr>
		<td class="cell_header"  width="15%">
			廃棄日
		</td>
		<td class="cell_field" width="35%">
			<span id="id_DateFrom" style>
				<% '--- 廃棄年 %>
				<select id="idSelYearFrom" name="selYearFrom" class="selNum4" onchange="afGetYoubiFrom()">
				    <% Call csMakeNumberListStep(xYear - 1, xYear, 1, 4, Cstr(xYear), Null, false) %>
				</select>
				<input type="hidden" id="idSelResetYearFrom" name="selResetYearFrom" value="">
				年
				<% '--- 廃棄月 %>
				<select id="idSelMonthFrom" name="selMonthFrom" class="selNum2" onchange="afGetYoubiFrom()">
					<% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2), Null, false) %>
				</select>
				<input type="hidden" id="idSelResetMonthFrom" name="selResetMonthFrom" value="">
				月
				<% '--- 廃棄日 %>
				<select id="idSelDayFrom" name="selDayFrom" class="selNum2" onchange="afGetYoubiFrom()">
					<% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), Null, false) %>
				</select>
				<input type="hidden" id="idSelResetDayFrom" name="selResetDayFrom" value="">
				日
				<% '--- 曜日、カレンダ %>
				<span id="idYoubiFrom"></span>&nbsp;
				<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					onclick="csSetCalender('idSelYearFrom','idSelMonthFrom','idSelDayFrom','生産日','',afGetYoubiFrom,'<%= CLng(xYear) - 1 %>','<%= CLng(xYear)%>',10,100);">
			</span>
		</td>
		<td class="cell_header" width="15%">
			廃棄対象
		</td>
		<td class="cell_field" width="35%">
			<input type="radio" value="<%=P_CON_HAIKI_TAISHO_MENU%>"        name="rdoHaiki" id="rdoHaiki_<%=P_CON_HAIKI_TAISHO_MENU%>" checked><label for="rdoHaiki_<%=P_CON_HAIKI_TAISHO_MENU%>">メニュー</label>&nbsp;&nbsp;&nbsp;
			<input type="radio" value="<%=P_CON_HAIKI_TAISHO_SHOKUZAI%>"    name="rdoHaiki" id="rdoHaiki_<%=P_CON_HAIKI_TAISHO_SHOKUZAI%>"  ><label for="rdoHaiki_<%=P_CON_HAIKI_TAISHO_SHOKUZAI%>"   >食材・半製品</label>
		</td>
	</tr>
	<tr>
		<%If apstrwkComType = CON_TENPO Then %>
		    <%'店舗ログインの場合は店舗選択不可 %>
		    <td class="cell_header" nowrap>
			    店舗
		    </td>
		    <td class="cell_field" style="padding: 3px;">
                <label id = "idTenpoSelector"><%=Trim(Session("wk_BrcName"))%></label>
		    </td>
		<%Else %>
		    <td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			    店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field" style="padding: 3px;">
			    <select id="idTenpoSelector" name="selTenpo" class="sel_100per">
			    </select>
		        <input type="hidden" id="idTenpoSelector_InitValue"     value="<% = xshokiTenpo%>">
			    <input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
			    <input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <!--
			    <input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="<% = aplngLogonKigyoCd %>">
			    -->
		    </td>
		<%End If %>
		<td class="cell_header">
			部門
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idBumonSelector" name="selBumon" style="width:98%;">
			</select>
			<% If apintTanaoroshiJisshiKbn = P_CON_TANAOROSHI_JISSHI_KBN_BUMON And xshokiBumon = 0 Then %>
			<input type="hidden" id="idBumonSelector_InitValue"         value="<% = 0%>">

			<% Else %>
			<input type="hidden" id="idBumonSelector_InitValue"         value="<% = xshokiBumon%>">
			<% End If %>
			<input type="hidden" id="idBumonSelector_FlagNoSelect"		value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1", 1, 0) %>">
			<input type="hidden" id="idBumonSelector_NoSelectLabelType"	value="<% = G_CON_NOSELECT_LABEL_TYPE_BLANK %>">
			<input type="hidden" id="idBumonSelector_EnableNoConfig"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1", 0, 1) %>">
			<input type="hidden" id="idBumonSelector_OneDataAutoSelected"	value="<% = cfIIf(apintTanaoroshiJisshiKbn = "1" , 1, 0) %>">				
			<input type="hidden" id="idBumonSelector_ValueType"         value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idBumonSelector_IdKigyoSelect"     value="<% = aplngLogonKigyoCd %>">
			<input type="hidden" id="idBumonSelector_IdTenpoSelect"     value="idTenpoSelector">
            <input type="hidden" id="idBumonSelector_BumonKitenDate" value="<% = apstrZaikoShimeNextYMD %>" >
		</td>
	</tr>
	</table>
	
    <br />
    
<% '--- 廃棄メニュー検索 %>
    <div id="divMenu" style="display:none;">
	    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <tr>
		    <td class="cell_header" align="center" colspan="4">
			    廃棄メニュー検索
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header" width="15%">
			    ﾒﾆｭｰｸﾞﾙｰﾌﾟ
		    </td>
		    <td class="cell_field" width="35%">
			    <select id="idMenuGroupSelector" name="selMenuGroup" class="sel_100per" size="4" multiple></select>
    			
			    <input type="hidden" id="idMenuGroupSelector_InitValue"        value="0">
			    <input type="hidden" id="idMenuGroupSelector_FlagNoSelect"     value="1">
			    <input type="hidden" id="idMenuGroupSelector_ValueType"        value="<% = G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			    <input type="hidden" id="idMenuGroupSelector_IdTenpoSelect"     value="idTenpoSelector">
			    <input type="hidden" id="idMenuGroupSelector_IdBumonSelect"     value="idBumonSelector">
    			
		    </td>		
		    <td class="cell_header" width="15%">
			    ﾒﾆｭｰ部門
		    </td>
		    <td class="cell_field" width="35%">
			    <select id="idMenuBumonSelector" name="selMenuBumon"  style="width:98%;" size="4" multiple></select>
    			
			    <input type="hidden" id="idMenuBumonSelector_InitValue"        value="0">
			    <input type="hidden" id="idMenuBumonSelector_FlagNoSelect"     value="1">
			    <input type="hidden" id="idMenuBumonSelector_ValueType"        value="<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT %>">
			    <input type="hidden" id="idMenuBumonSelector_GyotaiTenpoKubun" value="<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION %>">				
			    <input type="hidden" id="idMenuBumonSelector_IdTenpoSelect"    value="idTenpoSelector">
			    <%If apintUriageShiyoKbn = 1 Then %>
    			    <input type="hidden" id="idMenuBumonSelector_IdBumonSelect"    value="idBumonSelector">
			    <%End If %>
		    </td>
	    </tr>		
	    <tr>
		    <td class="cell_header">
			    ﾒﾆｭｰ分類1
		    </td>
		    <td class="cell_field">
			    <select id="idMenuBunrui1Selector" name="selMenuBunrui1" class="sel_100per" size="4" multiple></select>
    			
			    <input type="hidden" id="idMenuBunrui1Selector_InitValue"    value="0">
			    <input type="hidden" id="idMenuBunrui1Selector_FlagNoSelect" value="1">
			    <input type="hidden" id="idMenuBunrui1Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">				
		    </td>		
		    <td class="cell_header">
			    ﾒﾆｭｰ分類2
		    </td>
		    <td class="cell_field">
			    <select id="idMenuBunrui2Selector" name="selMenuBunrui2"  style="width:98%;" size="4" multiple></select>
			    <input type="hidden" id="idMenuBunrui2Selector_InitValue"    value="0">
			    <input type="hidden" id="idMenuBunrui2Selector_FlagNoSelect" value="1">
			    <input type="hidden" id="idMenuBunrui2Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">				
    			
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
			    ﾒﾆｭｰｺｰﾄﾞ
		    </td>
		    <td class="cell_field" colspan="3">
			    <div style="width:150px;" class="left">
				    <textarea name="txtMenuCode" id="txtMenuCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
                    <input type="hidden" id="hidMenuCodeMulti" name="hidMenuCodeMulti" value="" >
				    <input type="text" name="txtMenuCode_From" id="txtMenuCode_From" value="" maxlength="14" style="width:140px; ime-mode:disabled;">
			    </div>
			    <div style="vertical-align: top;" class="left">
				    &nbsp;～&nbsp;
				    <input type="text" name="txtMenuCode_To" id="txtMenuCode_To" value="" maxlength="14" style="width:140px; ime-mode:disabled;">
			    </div>
    			
			    <input type="radio" value="<%= P_CON_MEISAI_MENU_VALUE %>" 		name="rdoMenuCode" id="rdoMenuCode_<%= P_CON_MEISAI_MENU_VALUE %>" checked	><label for="rdoMenuCode_<%= P_CON_MEISAI_MENU_VALUE %>"		>値指定</label>
			    <input type="radio" value="<%= P_CON_MEISAI_MENU_VALUES %>" 	name="rdoMenuCode" id="rdoMenuCode_<%= P_CON_MEISAI_MENU_VALUES %>" 		><label for="rdoMenuCode_<%= P_CON_MEISAI_MENU_VALUES %>" 		>複数指定</label>
			    <input type="radio" value="<%= P_CON_MEISAI_MENU_FRONTMATCH %>" name="rdoMenuCode" id="rdoMenuCode_<%= P_CON_MEISAI_MENU_FRONTMATCH %>" 	><label for="rdoMenuCode_<%= P_CON_MEISAI_MENU_FRONTMATCH %>"	>前方一致</label>
			    <input type="radio" value="<%= P_CON_MEISAI_MENU_FANGE %>" 		name="rdoMenuCode" id="rdoMenuCode_<%= P_CON_MEISAI_MENU_FANGE %>" 			><label for="rdoMenuCode_<%= P_CON_MEISAI_MENU_FANGE %>" 		>範囲指定</label>
		    </td>
	    </tr>

	    <tr>
		    <td class="cell_header">
			    ﾒﾆｭｰ名称
		    </td>
		    <td class="cell_field" colspan="3">
			    ＊&nbsp;<input type="text" id="txtMenuNm" name="txtMenuNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
		    </td>
	    </tr>

        <tr>
		    <td class="cell_header">
			    入力実績
		    </td>
		    <td class="cell_field" colspan="3">
			    廃棄日から過去
			     <select id="idSelJissekiMenu" name="SelJissekiMenu" class="selNum2">
				    <% Call csMakeNumberList(P_CON_TAISHO_KIKAN_MIN, P_CON_TAISHO_KIKAN_MAX, P_CON_TAISHO_KIKAN_DIGIT, P_CON_TAISHO_KIKAN_DEFAULT, 0) %>
			     </select>
			     ヶ月以内に廃棄入力が行われたメニュー
		    </td>
        </tr>

        <% If apintProductionControlMenuViewKbn = P_CON_PRODUCTION_CONTROL_MENU_DISPLAY Then %>
        <% 'MNT_生産管理ｺﾝﾄﾛｰﾙにログイン企業のデータが存在する場合、「生産管理ﾒﾆｭｰ」を表示%>
	    <tr>
		    <td class="cell_header">
			    生産管理ﾒﾆｭｰ
		    </td>
		    <td class="cell_field" colspan="3">
			    <input type="radio" value="<%= P_CON_PRODUCTION_CONTROL_PLANNING_DATA_ON %>" name="rdoProductionControlMenu" id="rdoProductionControlMenu_<%= P_CON_PRODUCTION_CONTROL_PLANNING_DATA_ON%>"    ><label for="rdoProductionControlMenu_<%= P_CON_PRODUCTION_CONTROL_PLANNING_DATA_ON %>" >廃棄日に計画入力有りのﾒﾆｭｰのみ表示</label>
			    <input type="radio" value="<%= P_CON_PRODUCTION_CONTROL_RESULTS_DATA_ON %>"  name="rdoProductionControlMenu" id="rdoProductionControlMenu_<%= P_CON_PRODUCTION_CONTROL_RESULTS_DATA_ON %>"    ><label for="rdoProductionControlMenu_<%= P_CON_PRODUCTION_CONTROL_RESULTS_DATA_ON %>"  >廃棄日に実績入力有りのﾒﾆｭｰのみ表示</label>
			    <input type="radio" value="<%= P_CON_PRODUCTION_CONTROL_UNSPECIFIED %>"      name="rdoProductionControlMenu" id="rdoProductionControlMenu_<%= P_CON_PRODUCTION_CONTROL_UNSPECIFIED %>" checked><label for="rdoProductionControlMenu_<%= P_CON_PRODUCTION_CONTROL_UNSPECIFIED %>"      >指定無し</label>
		    </td>
        </tr>
        <% End If %>

	    <tr>
		    <td class="cell_header">
			    入力
		    </td>
		    <td class="cell_field">
			    <input type="radio" value="<%= P_CON_MEISAI_DATA_ALL %>"	name="rdoInputMenu" id="rdoInputMenu_<%= P_CON_MEISAI_DATA_ALL %>" checked	><label for="rdoInputMenu_<%= P_CON_MEISAI_DATA_ALL %>"		>全て</label>
			    <input type="radio" value="<%= P_CON_MEISAI_DATA_INPUT %>"	name="rdoInputMenu" id="rdoInputMenu_<%= P_CON_MEISAI_DATA_INPUT %>" 		><label for="rdoInputMenu_<%= P_CON_MEISAI_DATA_INPUT %>"	>有り</label>
			    <input type="radio" value="<%= P_CON_MEISAI_DATA_NONE %>"	name="rdoInputMenu" id="rdoInputMenu_<%= P_CON_MEISAI_DATA_NONE %>" 		><label for="rdoInputMenu_<%= P_CON_MEISAI_DATA_NONE %>"	>無し</label>
		    </td>
		    <td class="cell_header">
			    表示件数
		    </td>
		    <td class="cell_field">
			    <select id="idSelMenuKensu" name="selMenuKensu" class="selNum3">
			    <%
			    For xIdx = 5 To 25 Step 5 
			    %>
				    <option value="<%= xIdx %>"><%= xIdx %></option>
			    <%
			    Next
			    %>
				    <option value="50"	>50</option>
				    <option value="100"	>100</option>
			    </select>&nbsp;件
		    </td>
	    </tr>
	    </table>
    </div>

<% '--- 廃棄食材検索 %>
    <div id="divShokuzai" style="display:none;">
	    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <tr>
		    <td class="cell_header" align="center" colspan="4">
			    廃棄食材検索
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header" width="15%">
			    大分類
		    </td>
		    <td class="cell_field" style="padding: 3px;" width="35%">
			    <select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per"></select>
			    <input type="hidden" id="idDaiBunruiSelector_InitValue"    value="<%= 0 %>">
			    <input type="hidden" id="idDaiBunruiSelector_FlagNoSelect" value="1">
			    <input type="hidden" id="idDaiBunruiSelector_ValueType"    value="<%= G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		    </td>
		    <td class="cell_header" width="15%">
			    中分類
		    </td>
		    <td class="cell_field" style="padding: 3px;" width="35%">
			    <select id="idChuBunruiSelector" name="selChuBunrui"  style="width:98%;"></select>
			    <input type="hidden" id="idChuBunruiSelector_InitValue"    value="<%= 0 %>">
			    <input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="1">
			    <input type="hidden" id="idChuBunruiSelector_ValueType"    value="<%= G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI %>">
			    <input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"    value="idDaiBunruiSelector">
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
			    発注分類
		    </td>
		    <td class="cell_field">
			    <select id="idHacchuBunruiSelector" name="selHacchuBunruiList" class="sel_100per"></select>
			    <input type="hidden" id="idHacchuBunruiSelector_InitValue"     value="<%= 0 %>">
			    <input type="hidden" id="idHacchuBunruiSelector_FlagNoSelect"  value="1">
			    
                <input type="hidden" id="idHacchuBunruiSelector_EnableNotIncluded" value="<% = cfIIf(apintBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION, 0, 1) %>">
                <input type="hidden" id="idHacchuBunruiSelector_EnableIncludedAny" value="<% = cfIIf(apintBunruiBetsuTanaKubun = P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI, 1, 0) %>">
                <input type="hidden" id="idHacchuBunruiSelector_UseDateFrom"        value="<% cwStr(apdateHacchuBunruiUseDateFrom) %>">
                <input type="hidden" id="idHacchuBunruiSelector_UseDateTo"          value="<% cwStr(apdateHacchuBunruiUseDateTo) %>">
			    <input type="hidden" id="idHacchuBunruiSelector_IdTenpoSelect" value="idTenpoSelector">
			    <input type="hidden" id="idHacchuBunruiSelector_IdBumonSelect" value="idBumonSelector">

		    </td>
		    <td class="cell_header">
			    対象食材
		    </td>
		    <td class="cell_field">
			    <input type="radio" value="<%= P_CON_TAISHO_SHOKUZAI_ALL %>"	    name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_TAISHO_SHOKUZAI_ALL %>"      checked	><label for="rdoShokuzai_<%= P_CON_TAISHO_SHOKUZAI_ALL %>"		    >全て</label>
			    <input type="radio" value="<%= P_CON_TAISHO_SHOKUZAI_SHOKUZAI %>"	name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_TAISHO_SHOKUZAI_SHOKUZAI %>" 		    ><label for="rdoShokuzai_<%= P_CON_TAISHO_SHOKUZAI_SHOKUZAI %>"	    >食材のみ</label>
			    <input type="radio" value="<%= P_CON_TAISHO_SHOKUZAI_HANSEIHIN %>"	name="rdoShokuzai" id="rdoShokuzai_<%= P_CON_TAISHO_SHOKUZAI_HANSEIHIN %>" 		    ><label for="rdoShokuzai_<%= P_CON_TAISHO_SHOKUZAI_HANSEIHIN %>"    >半製品のみ</label>
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header">
			    食材コード
		    </td>
		    <td class="cell_field" colspan="3">
			    <div style="width:150px;" class="left">
				    <textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
                    <input type="hidden" id="hidSyokuzaiCodeMulti" name="hidSyokuzaiCodeMulti" value="" >

				    <input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			    </div>
			    <div style="vertical-align: top;" class="left">
				    &nbsp;～&nbsp;
				    <input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			    </div>
    			
			    <input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoShokuzaiCode" id="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
			    <input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoShokuzaiCode" id="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
			    <input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoShokuzaiCode" id="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
			    <input type="radio" value="<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoShokuzaiCode" id="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoShokuzaiCode_<%= P_CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
		    </td>
	    </tr>

	    <tr>
		    <td class="cell_header">
			    食材名称
		    </td>
		    <td class="cell_field" colspan="3">
			    ＊&nbsp;<input type="text" id="txtShokuzaiNm" name="txtShokuzaiNm" value="" maxlength="50" style="width:300px;" />&nbsp;＊
		    </td>
	    </tr>

        <tr>
		    <td class="cell_header">
			    入力実績
		    </td>
		    <td class="cell_field" colspan="3">
			    廃棄日から過去
			     <select id="idSelJissekiShokuzai" name="SelJissekiShokuzai" class="selNum2">
				    <% Call csMakeNumberList(P_CON_TAISHO_KIKAN_MIN, P_CON_TAISHO_KIKAN_MAX, P_CON_TAISHO_KIKAN_DIGIT, P_CON_TAISHO_KIKAN_DEFAULT, 0) %>
			     </select>
			     ヶ月以内に廃棄入力が行われた食材
		    </td>
        </tr>

        <tr>
	        <td class="cell_header">
		        入力
	        </td>
            <td class="cell_field">
	            <input type="radio" value="<%= P_CON_MEISAI_DATA_ALL %>"	name="rdoInputShokuzai" id="rdoInputShokuzai_<%= P_CON_MEISAI_DATA_ALL %>" checked	><label for="rdoInputShokuzai_<%= P_CON_MEISAI_DATA_ALL %>"		>全て</label>
	            <input type="radio" value="<%= P_CON_MEISAI_DATA_INPUT %>"	name="rdoInputShokuzai" id="rdoInputShokuzai_<%= P_CON_MEISAI_DATA_INPUT %>" 		><label for="rdoInputShokuzai_<%= P_CON_MEISAI_DATA_INPUT %>"	>有り</label>
	            <input type="radio" value="<%= P_CON_MEISAI_DATA_NONE %>"	name="rdoInputShokuzai" id="rdoInputShokuzai_<%= P_CON_MEISAI_DATA_NONE %>" 		><label for="rdoInputShokuzai_<%= P_CON_MEISAI_DATA_NONE %>"	>無し</label>
            </td>
	        <td class="cell_header">
		        入力単位
	        </td>
            <td class="cell_field">
	            <input type="radio" value="<%= P_CON_MEISAI_TANI_CHORI %>"	name="rdoInputTani" id="rdoInputTani_<%=P_CON_MEISAI_TANI_CHORI%>" checked  ><label for="rdoInputTani_<%= P_CON_MEISAI_TANI_CHORI %>"	>調理単位</label>
	            <input type="radio" value="<%= P_CON_MEISAI_TANI_TANKA %>"	name="rdoInputTani" id="rdoInputTani_<%=P_CON_MEISAI_TANI_TANKA%>" 		    ><label for="rdoInputTani_<%= P_CON_MEISAI_TANI_TANKA %>"	>単価（在庫）単位</label>
            </td>
        </tr>
        <tr>
        <% If apintZaikoKeijoKbn = P_CON_ZAIKOKEIJO_KBN_ON Then %>
        <% 'M_在庫ｺﾝﾄﾛｰﾙ.経費科目在庫計上区分が０の場合、経費科目食材を表示%>
            <td class="cell_header">
	            経費科目食材
            </td>
            <td class="cell_field">
	            <input type="radio" value="<%= P_CON_KEIHI_KAMOKU_OFF %>"	name="rdoKeihiKamoku" id="rdoKeihiKamoku_<%= P_CON_KEIHI_KAMOKU_OFF %>" checked	><label for="rdoKeihiKamoku_<%= P_CON_KEIHI_KAMOKU_OFF %>"		>含まない</label>
	            <input type="radio" value="<%= P_CON_KEIHI_KAMOKU_ON %>"	name="rdoKeihiKamoku" id="rdoKeihiKamoku_<%= P_CON_KEIHI_KAMOKU_ON %>" 		><label for="rdoKeihiKamoku_<%= P_CON_KEIHI_KAMOKU_ON %>"	>含む</label>
            </td>
        <%  xColspan = 0 %>
        <% End If %>
	        <td class="cell_header">
		        表示件数
	        </td>
	        <td class="cell_field" colspan="<%=xColspan%>">
		        <select id="idselShokuzaiKensu" name="selShokuzaiKensu" class="selNum3">
		        <%
		        For xIdx = 5 To 25 Step 5 
		        %>
				    <option value="<%= xIdx %>"><%= xIdx %></option>
		        <%
		        Next
		        %>
			        <option value="50"	>50</option>
			        <option value="100"	>100</option>
		        </select>&nbsp;件
	        </td>
        </tr>
	    </table>
    </div>
	
	<table width="100%">
		<tr>
			<td>
				<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" alt="入力リセット" class="img_button img_right" style="margin-top:5px;" name="imgReset" id="imgReset"/>
			</td>
		</tr>
	</table>

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"       value="idFrmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />

	<%'個別画面用hidden項目 %>
	<input type="hidden" id="idLogName"			value="<%= apstrLogName %>"/>
	<input type="hidden" id="hidKessanDay"		value="<%= apintKessanDay %>" />
	<input type="hidden" id="hidGatsudoFlg"		value="<%= apintGatsudoFlg %>" />
	<input type="hidden" id="idKitenDay"		value="<%= apstrKitenDay %>"/>
	<input type="hidden" id="hidExistBumonFlg"	value="<%= apblnExistBumonFlg %>" />
	<input type="hidden" id="hidTanaoroshiJisshiKbn" value="<%= apintTanaoroshiJisshiKbn %>"/>
	
	<input type="hidden" id="hidMenuListCnt"    value="<%= apintMenuListCnt %>" />
	<input type="hidden" id="hidMenuListCsv"    value="<%= xStrMenuCdListCsv %>" />

	<input type="hidden" id="hidDispFlg"		value=0 />
</form>
</div>



<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto; width:auto;">

</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">明細テストレイヤー</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
'仕入先検索レイヤー用
Call csCreateShiiresakiSearchLayerHtml_Param(False)
%>

<%
End Sub

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function

Function afGetFcModeName()
'************************************************************************
'*  関数名      : Function afGetFcModeName()
'*  機能概要    : FC区分の名称を返却する
'*  引数        : 無し
'*  戻り値      : FC区分の名称
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
	Select Case apintFcMode
	Case G_CON_FC_MODE_NORMAL
		afGetFcModeName = "通常ログイン"
	Case G_CON_FC_MODE_SEE
		afGetFcModeName = "ＦＣジー"
	Case G_CON_FC_MODE_SER
		afGetFcModeName = "ＦＣザー"
	Case G_CON_FC_MODE_SVR
		afGetFcModeName = "ＳＶＲ"
	End Select
End Function
%>

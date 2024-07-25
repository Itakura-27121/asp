<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14.8.29  商品情報表示レイヤーを利用 by 末永
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 14.12.24 発注支援対応 by 森川
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.9  発注分類の連動設定を修正 by 吉村
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】部門セレクトも初期表示時の待ち合わせ対応に設定 by 吉村
'*              : Rev 21.9.3   No.261 発注支援機能の強化（s-1122） by 鈴木
'*              : Rev 22.4.7   No.321 発注支援機能の強化（s-1149） by 川上
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'*              : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************
	Dim xIdx
    Dim xColSpan
    Dim xWidth1
    Dim xWidth2
    Dim xWidth3
    Dim xWidth4
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
<div class="FixedAreaKensaku" id='idDivKensaku'><!--固定エリア開始-->
<%Else%>
<div class="">
<%End If%>
<% If apblnConst_DebugMode Then %>
【prototype】▼情報表示部DIV▼<br>
<div id="divInfo" style="height:auto; width:600px; padding:10px;">
	<table>
	<colgroup>
		<col width="90px" />
		<col width="120px" />
		<col width="100px" />
		<col width="200px" />
	</colgroup>
	<tr>
		<td>利用者区分</td>
		<td>
			<% = afGetComTypeConstName() %>
		</td>
		<td>ログオン企業CD</td>
		<td>
			<% = aplngLogonKigyoCd %>
		</td>
	</tr>
	<tr>
		<td>FC区分</td>
		<td>
			<% = afGetFcModeName() %>
		</td>
		<td>ログオンユーザ</td>
		<td>
			<% = apstrLogonUserId %>
		</td>
	</tr>
	</table>
</div>
<% End If %>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<% If apblnConst_DebugMode Then %>
【prototype】▼検索条件入力部DIV▼<br>
<% End If %>
<form name='frmKensaku' id='frmKensaku'>
<%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:1020px;">
<%Else%>
<div id="divKensaku" class="divKensakuFrame" style="height:auto; border-style:none;">
<%End If%>
    <table width="100%"  id="tblKensaku">
        <tr>
            <td>
                <%Select Case cfGetDeviceTypeWithoutOS()
                Case G_CON_DEVICE_PC
                    xColSpan = "colspan=3"%>
	                <table width="910px" class="tbl_radius tbl_shadow">
                <%Case G_CON_DEVICE_TABLET
                    xColSpan = "colspan=3"%>
	                <table width="100%" class="tbl_radius tbl_shadow">
                <%Case G_CON_DEVICE_SMARTPHONE
                    xColSpan = ""%>
	                <table width="350px" class="tbl_radius tbl_shadow">
                <%End Select%>
                        
                        
                <%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                        <%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
                            <tr class="cell_searchtitle  HideSearchConditionNotPC" id='idSearchHeader'>
                            <td style="width:100%;" colspan="3" align="right">
                                検索条件
                            </td>
                            <td  align="right">                                
                        <%Else%>
	                        <tr class="cell_searchtitle HideSearchCondition  HideSearchConditionNotPC"  id='Tr1'>
                            <td width="100%" colspan="2"><table width="100%">
                                <tr width="100%"><td style="width:50%;" align="right">
                                    検索条件    
                                </td>
                                <td style="width:50%;" align="right">
                        <%End If%>
                            <table class="tblKensakuToggle" id="idKensakuToggle">
                                <td><img src="<%cwStr(G_CON_IMG_BTN_CLOSE_SEARCHCRITERIA)%>"></td>
                            </tr>
                            </table>
                            <%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
                                </td>
                                </table>
                            <%End If%>
                        </td>
                    </tr>
                <%End If%>

                <%If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_PC Then%>
                    <%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
                        xWidth1 = "style=&quot;width:15%;&quot;"
                        xWidth2 = "style=&quot;width:20%;&quot;"
                        xWidth3 = "style=&quot;width:15%;&quot;"
                        xWidth4 = "style=&quot;width:50%;&quot;"
                    Else
                        xWidth1 = "style=&quot;width:30%;&quot;min-width:80px;&quot;"
                        xWidth2 = ""
                        xWidth3 = ""
                        xWidth4 = ""
                    End If%>
                    <!--発注想定日・表示順-->
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
		                <td class="cell_header" <%cwStr(xWidth1)%>>
			                発注想定日
		                </td>
		                <td class="cell_field" <%cwStr(xWidth2)%>>
                            <%=apHatchuSoteibiForDisplay %>
		                </td>
                        <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
	                        </tr>
	                        <tr class="HideSearchCondition HideSearchConditionNotPC">
                        <%End If%>
		                <td class="cell_header" <%cwStr(xWidth3)%>>
			                表示順
		                </td>
		                <td class="cell_field" <%cwStr(xWidth4)%>>
                             <%=apHyojijunMeisho %>
		                </td>
	                </tr>

                    <!--店舗名・部門名-->
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
		                <td class="cell_header">
			                店舗名
		                </td>
		                <td class="cell_field">
                             <%=apstrReqTenpoMeisho%>
		                </td>
                        <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
	                        </tr>
	                        <tr class="HideSearchCondition HideSearchConditionNotPC">
                        <%End If%>
		                <td class="cell_header">
			                部門名
		                </td>
		                <td class="cell_field">
                            <% If CLng(apintReqZenBumonFlag) = 1 Then %>
                                <span>全部門</span>
			                    <input type="hidden" id="idBumonSelector" value="0">
                            <% Else %>
			                    <select id="idBumonSelector" name="selBumon" class="sel_100per WaitTarget" onchange="">
			                    </select>
			                    <input type="hidden" id="idBumonSelector_InitValue"     value="<% cwStr(apintReqBumonCd)%>">
			                    <input type="hidden" id="idBumonSelector_FlagNoSelect"  value="1">
			                    <input type="hidden" id="idBumonSelector_ValueType"     value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
			                    <input type="hidden" id="idBumonSelector_ValueKigyoCd"  value="<%cwStr(aplngLogonKigyoCd)%>">
			                    <input type="hidden" id="idBumonSelector_ValueTenpoCd"  value="<%cwStr(apintReqTenpoCd)%>">
                            <% End If %>
		                </td>
	                </tr>
                <%End If%>
                <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                    <!--PC-->
                    <!--表示件数-->
	                <tr class="HideSearchCondition">
		                <td class="cell_header" style="width:10%;">
			                表示件数
		                </td>
		                <td class="cell_field" style="width:40%;">
			                <select id="idHyojiKensu" class="selNum3">
			                <% For xIdx = 0 To UBound(aparrMaxCount)
                                If aparrMaxCount(xIdx) = P_CON_MAX_COUNT_DEFAULT Then%>
				                <option value="<% = aparrMaxCount(xIdx) %>" selected><% = aparrMaxCount(xIdx) %></option>
                              <%Else%>
				                <option value="<% = aparrMaxCount(xIdx) %>"><% = aparrMaxCount(xIdx) %></option>
                              <%End If
			                   Next %>
			                </select> 件
		                </td>
		                <td class="cell_header" style="width:10%;">
			                表示順
		                </td>
		                <td class="cell_field" style="width:40%;">
                             <%=apHyojijunMeisho %>
		                </td>
                <%Else%>
                    <!--タブレット・スマホ-->
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
                        <!--科目指定-->
		                <td class="cell_header">
			                科目指定
		                </td>
		                <td class="cell_field BoldRed">
                            <%If apintReqShiteiKamokuCD <> 0 Then %>
                                <%=apstrReqShiteiKamokuMeisho%>
                            <%End If%>
		                </td>
                    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
	                    </tr>
	                    <tr class="HideSearchCondition HideSearchConditionNotPC">
                    <%End If%>
                        <!--表示件数-->
		                <td class="cell_header">
			                表示件数
		                </td>
		                <td class="cell_field">
			                <select id="idHyojiKensu" class="selNum3">
			                <% For xIdx = 0 To UBound(aparrMaxCount)
                                If aparrMaxCount(xIdx) = P_CON_MAX_COUNT_DEFAULT Then%>
				                <option value="<% = aparrMaxCount(xIdx) %>" selected><% = aparrMaxCount(xIdx) %></option>
                              <%Else%>
				                <option value="<% = aparrMaxCount(xIdx) %>"><% = aparrMaxCount(xIdx) %></option>
                              <%End If
			                   Next %>
			                </select> 件
		                </td>
                <%End If%>
	            </tr>
            <!--部門名-->
            <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
            <tr>   
		        <td class="cell_header" style="width:10%;">
			        部門名
		        </td>
		        <td <%cwStr(xColSpan)%> class="cell_field" style="width:90%;">  
                    <% If CLng(apintReqZenBumonFlag) = 1 Then %>
                        <span>全部門</span>
			            <input type="hidden" id="idBumonSelector" value="0">
                    <% Else %>
			            <select id="idBumonSelector" name="selBumon" class="sel_100per WaitTarget" onchange="">
			            </select>
			            <input type="hidden" id="idBumonSelector_InitValue" value="<% cwStr(apintReqBumonCd)%>">
			            <input type="hidden" id="idBumonSelector_FlagNoSelect"  value="1">
			            <input type="hidden" id="idBumonSelector_ValueType"     value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
			            <input type="hidden" id="idBumonSelector_ValueKigyoCd"  value="<%cwStr(aplngLogonKigyoCd)%>">
			            <input type="hidden" id="idBumonSelector_ValueTenpoCd"  value="<%cwStr(apintReqTenpoCd)%>">
                    <% End If %>
                </td>
            </tr>
            <%End If%>
            <!--発注分類-->
                <%If CLng(apintreqHyojiKensakuKomokuHatchuBunrui) = 1 Then
                    '表示検索項目の場合%>
	                <tr class="HideSearchConditionNotPC">
                <%Else %>
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
                <%End If %>
		            <td class="cell_header">
			            発注分類
		            </td>
		            <td <%=xColSpan%> class="cell_field" style="padding: 3px;">
                        <select id="idHacchuBunruiSelector" name="selHacchuBunrui" class="sel_100per WaitTarget" <% cwStr(cfIIf(afIsTransitionFromTHF100_Circle(), "", "disabled")) %>>
                        </select>
                        <input type="hidden" id="idHacchuBunruiSelector_InitValue"          value="<%=cfIIf(apintReqHatchuBunruiCD="0","",apintReqHatchuBunruiCD)%>">
                        <input type="hidden" id="idHacchuBunruiSelector_InitValue_Second"   value="<%=cfIIf(apstrHacchuBunruiCdInitValue_Second="0","",apstrHacchuBunruiCdInitValue_Second)%>">
                        <input type="hidden" id="idHacchuBunruiSelector_DisableAutoLinkage" value="1">
                        <input type="hidden" id="idHacchuBunruiSelector_IdTenpoSelect"      value="">
                        <% If aplngHacchuBunruiCtrl_Bumon = 1 And CLng(apintReqZenBumonFlag) <> 1 Then %>
                        <input type="hidden" id="idHacchuBunruiSelector_IdBumonSelect"      value="idBumonSelector">
                        <% End If %>
                        <% If aplngHacchuBunruiCtrl_Shiiresaki = 1 And Not(afIsTransitionFromTHF100_Circle()) Then %>
                        <input type="hidden" id="idHacchuBunruiSelector_IdShiiresakiSelect" value="idShiiresakiSelector">
                        <% End If %>
                        <input type="hidden" id="idHacchuBunruiSelector_TenpoCD"            value="<%=apintReqTenpoCd%>">
                        <input type="hidden" id="idHacchuBunruiSelector_ShiiresakiCD"       value="<%=apintReqHaisoKubun & aplngReqShiiresakiCD%>">
                        <input type="hidden" id="idHacchuBunruiSelector_FlagKeepSelected"   value="1">
		            </td>
	            </tr>
            <!--仕入先名-->
                <%If CLng(apintreqHyojiKensakuKomokuShiiresaki) = 1 Then
                    '表示検索項目の場合%>
	                <tr>
                <%Else %>
	                <tr class="HideSearchCondition">
                <%End If%>
                <%If afIsTransitionFromTHF100_Circle() Then%>
		            <td class="cell_header">
			            仕入先名
		            </td>
		            <td <%=xColSpan%> class="cell_field" style="padding: 3px;">
                        <%=aplngReqShiiresakiMeisho%>
                        <input type="hidden" id="idShiiresakiSelector" value="<%=Request("hidHaisoKubun") & Request("hidShiiresakiCD")%>" />
		            </td>
                <%Else%>
		            <td class="cell_header_search Shiiresaki_thf020_SearchAreaOpener" style="cursor:pointer;">
			            仕入先名
			            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			            <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
			            <input type="hidden" class="LayerTop"  value="100" />
			            <input type="hidden" class="LayerLeft" value="5" />
		            </td>
		            <td <%=xColSpan%> class="cell_field" style="padding: 3px;" id="idTdShiiresaki">
			            <select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per WaitTarget">
			            </select>
<!--			            <input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			            <input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="1">
			            <input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU %>">
			            <input type="hidden" id="idShiiresakiSelector_IdKigyoSelect" value="idKigyoSelector">
			            <input type="hidden" id="idShiiresakiSelector_IdTenpoSelect" value="idTenpoSelector">-->
			            <input type="hidden" id="idShiiresakiSelector_TenpoCD"                   value="<%=apintReqTenpoCd%>">
			            <input type="hidden" id="idShiiresakiSelector_Kijunbi"                   value="<%=apstrReqHatchuSoteibi%>">
			            <input type="hidden" id="idShiiresakiSelector_WorkCreateDateTime_THF100" value="<%=apstrReqWorkCreateDateTime_THF100%>">
		            </td>
                    <%If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC And afIsTransitionFromTHF100_Input Then%>
                        <td>
                            <table width="100px" class="tblSearchBtn" id="idSearch_Meisai" style="display:none;">
                            <tr>
                                <td><img src="<%=G_CON_IMG_ICON_MARK_SEARCH%>"></td>
                                <td>検　索</td>
                            </tr>
                            </table>
                        </td>
                        <td>
                            <table width="100px" class="tblSearchBtn" id="idOrderEnteredSearch_Meisai" style="display:none;">
                            <tr>
                                <td><img src="<%=G_CON_IMG_ICON_MARK_SEARCH%>"></td>
                                <td>発注済検索</td>
                            </tr>
                            </table>
                        </td>
                    <%End If%>
                <%End If %>
	            </tr>
            <!--配送パターン-->
                <%If CLng(apintreqHyojiKensakuKomokuHaisoPattern) = 1 Then
                    '表示検索項目の場合%>
	                <tr class="HideSearchConditionNotPC">
                <%Else %>
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
                <%End If %>
		            <td class="cell_header"style="white-space: nowrap;">
			            配送パターン
		            </td>
		            <td <%=xColSpan%> class="cell_field" style="padding: 3px;">
                        <%If afIsTransitionFromTHF100_Circle() Then%>
                            <%=apintReqHaisoPatternMeisho%>
                            <input type="hidden" id="idHaisoPatternSelector" value="<%=Request("hidHaisoPatternCD")%>" />
                        <%Else %>
			                <select id="idHaisoPatternSelector" name="selHaisoPattern" class="sel_100per WaitTarget">
			                </select>
			                <input type="hidden" id="idHaisoPatternSelector_InitValue"                 value="0">
			                <input type="hidden" id="idHaisoPatternSelector_FlagNoSelect"              value="1">
			                <input type="hidden" id="idHaisoPatternSelector_NoSelectLabelType"         value="0">
			                <input type="hidden" id="idHaisoPatternSelector_ValueType"                 value="<% = G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
			                <input type="hidden" id="idHaisoPatternSelector_IdShiiresakiSelect"        value="idShiiresakiSelector">
			                <input type="hidden" id="idHaisoPatternSelector_FlagKeepSelected"          value="0">
			                <input type="hidden" id="idHaisoPatternSelector_KigyoCd"                   value="<%=Session("wk_ComCd")%>">
			                <input type="hidden" id="idHaisoPatternSelector_TenpoCd"                   value="<%=apintReqTenpoCd%>">
			                <input type="hidden" id="idHaisoPatternSelector_ShiiresakiCd"              value="">
			                <input type="hidden" id="idHaisoPatternSelector_CreateDate"                value="">
			                <input type="hidden" id="idHaisoPatternSelector_HacchuDate"                value="">
			                <input type="hidden" id="idHaisoPatternSelector_HacchuSoutei"              value="<%=apstrReqHatchuSoteibi%>">
			                <input type="hidden" id="idHaisoPatternSelector_WorkCreateDateTime_THF100" value="<%=apstrReqWorkCreateDateTime_THF100%>">
                        <%End If %>
		            </td>
	            </tr>
            <!--食材大分類-->
                <%If CLng(apintreqHyojiKensakuKomokuShokuzaiDaibunrui) = 1 Then
                    '表示検索項目の場合%>
	                <tr class="HideSearchConditionNotPC">
                <%Else %>
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
                <%End If %>
		            <td class="cell_header">
			            食材大分類
		            </td>
		            <td <%=xColSpan%> class="cell_field" style="padding: 3px;">
			            <select id="idDaiBunruiSelector" name="selDaiBunrui" class="sel_100per WaitTarget">
			            </select>
			            <input type="hidden" id="idDaiBunruiSelector_InitValue"     value="<% = 0 %>">
			            <input type="hidden" id="idDaiBunruiSelector_FlagNoSelect"  value="1">
			            <input type="hidden" id="idDaiBunruiSelector_ValueType"     value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			            <!--<input type="hidden" id="idDaiBunruiSelector_IdKigyoSelect" value="idKigyoSelector">-->
			            <!--<input type="hidden" id="idDaiBunruiSelector_FlagKeepSelected" value="0">-->
		            </td>
	            </tr>
            <!--食材中分類-->
                <%If apShokuzaiChubunruiDisplayFlag = True Then %>
                    <!--食材中分類を表示する場合-->
                    <%If CLng(apintreqHyojiKensakuKomokuShokuzaiChubunrui) = 1 Then
                        '表示検索項目の場合%>
	                    <tr class="HideSearchConditionNotPC">
                    <%Else %>
	                    <tr class="HideSearchCondition HideSearchConditionNotPC">
                    <%End If %>
		                <td class="cell_header">
			                食材中分類
		                </td>
		                <td <%=xColSpan%> class="cell_field" style="padding: 3px;">
			                <select id="idChuBunruiSelector" name="selChuBunrui" class="sel_100per WaitTarget">
			                </select>
			                <input type="hidden" id="idChuBunruiSelector_InitValue"     value="<% = 0 %>">
			                <input type="hidden" id="idChuBunruiSelector_FlagNoSelect"  value="2">
			                <input type="hidden" id="idChuBunruiSelector_ValueType"     value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			                <!--<input type="hidden" id="idChuBunruiSelector_IdKigyoSelect" value="idKigyoSelector">-->
			                <input type="hidden" id="idChuBunruiSelector_IdDaiBunrui" value="idDaiBunruiSelector">
			                <!--<input type="hidden" id="idChuBunruiSelector_FlagKeepSelected" value="0">-->
		                </td>
	                </tr>
                <%Else%>
                    <!--食材中分類を表示しない場合-->
                    <input type="hidden" id="idChuBunruiSelector"  value="0">
                <%End If%>
            <!--食材コード-->
                <%If CLng(apintReqHyojiKensakuKomokuShokuzaiCD) = 1 Then
                    '表示検索項目の場合%>
	                <tr class="HideSearchConditionNotPC">
                <%Else %>
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
                <%End If %>
		            <td class="cell_header">
			            食材コード
		            </td>
                    <td <%=xColSpan%> class="cell_field">
                 <%If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then%>
			         <span style="width:150px;">
				         <textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="5" style="display:none;width:140px; ime-mode:disabled;"></textarea>
                         <input type="hidden" id="hidSyokuzaiCodeTmp" />
				         <input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			         </span>
			         <span style="vertical-align: top;">
				         &nbsp;～&nbsp;
				         <input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			         </span>
                     <span style="vertical-align: top; white-space: nowrap;">
			         <input type="radio" value="0" name="rdoShokuzai" id="rdoShokuzai_0" checked>
			         <label for="rdoShokuzai_0">値指定</label>
			         <input type="radio" value="1" name="rdoShokuzai" id="rdoShokuzai_1">
			         <label for="rdoShokuzai_1">複数指定</label>
			         <input type="radio" value="2" name="rdoShokuzai" id="rdoShokuzai_2">
			         <label for="rdoShokuzai_2">前方一致</label>			
			         <input type="radio" value="3" name="rdoShokuzai" id="rdoShokuzai_3">
			         <label for="rdoShokuzai_3">範囲指定</label>
                     </span>
                  <%Else%>
                     <span style="width:150px;">
				        <textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="5" style="display:none;width:140px; ime-mode:disabled;"></textarea>
                        <input type="hidden" id="hidSyokuzaiCodeTmp" />
				        <input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			         </span>
			         <span style="vertical-align: top;">
				         &nbsp;～&nbsp;
				         <input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
			         </span>
                     <span style="vertical-align: top; white-space: nowrap;">
			         <input type="radio" value="0" name="rdoShokuzai" id="rdoShokuzai_0" checked>
			         <label for="rdoShokuzai_0">値指定</label>
			         <input type="radio" value="1" name="rdoShokuzai" id="rdoShokuzai_1">
			         <label for="rdoShokuzai_1">複数指定</label>
                     <br/>
			         <input type="radio" value="2" name="rdoShokuzai" id="rdoShokuzai_2">
			         <label for="rdoShokuzai_2">前方一致</label>			
			         <input type="radio" value="3" name="rdoShokuzai" id="rdoShokuzai_3">
			         <label for="rdoShokuzai_3">範囲指定</label>
                     </span>
                  <%End If%>
		            </td>
	            </tr>
            <!--食材名称-->
                <%If CLng(apintReqHyojiKensakuKomokuShokuzaiMeisho) = 1 Then
                    '表示検索項目の場合%>
	                <tr class="HideSearchConditionNotPC">
                <%Else %>
	                <tr class="HideSearchCondition HideSearchConditionNotPC">
                <%End If %>
		            <td class="cell_header">
			            食材名称
		            </td>
		            <td <%=xColSpan%> class="cell_field">
                    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
			            <span>＊<input type="text" name="txtTest" id="idShokuzaiMeisho" maxlength="50" style="width:80%;" value=""/>＊</span>
                    <%Else%>
			            ＊<input type="text" name="txtTest" id="idShokuzaiMeisho" maxlength="50" style="width:300px;" value=""/>＊
                    <%End If%>
		            </td>
	            </tr>
	            <%If apUseHatchuSupportFlag Then%>
	                <tr>
	                    <td class="cell_header" style="white-space:nowrap;">
			                発注点数量パターン
		                </td>
		                <td <%=xColSpan%> class="cell_field">
			                <select id="idHatchuAmountPatternSelector" name="selHatchuAmountPattern" style="width:200px" onchange="asChangeHatchuSupportDisplay();">
                                <% Call csMakeTblList3(aparrHatchuAmountPatternTbl, apintHatchuAmountPatternCnt, 0, 1, 0, "0", "支援機能を使わない") %>
                            </select>
                            <span class="HatchuSupportItem nodisp">で発注量を算出して検索</span>
                            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                                <br />
                            <%Else %>
                                &nbsp;
                            <%End If%>
                            <label for="idchkOverwrite" class="HatchuSupportItem nodisp">
                                <input type="checkbox" id="idchkOverwrite" class="HatchuSupportItem nodisp" value="1">
                                入力済分を上書きする
                            </label>
		                </td>
	                </tr>
	            <%Else%>
	                <input type="hidden" id="idHatchuAmountPatternSelector" value="0" />
	                <input type="hidden" id="idchkOverwrite" value="0" />
	            <%End If%>
                <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
	                <tr class="HideSearchConditionNotPC">
		                <td class="cell_header">
			                入力補助
		                </td>
		                <td class="cell_field">
			                <input type="checkbox" id="idDisplayButton" />
                            <label for="idDisplayButton">ボタン表示</label>
		                </td>
	                </tr>
                <%End If%>

                    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                        <!--入力リセット-->
                        <tr>
                            <td colspan=4>
                                <table width="100%">
                                    <tr>
                                        <td>
                                            【発注想定日】：<%=apHatchuSoteibiForDisplay %>　　【店舗名】：<%=apstrReqTenpoMeisho%>　　
                                        </td>
                                        <td>
                                            <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgSubClear" alt="入力リセット" class="img_right img_button"/>
                                        </td>
                                    </tr>
                                </table>
                            </td>
                        </tr>
                    <%Else%>
                        <!--フッター-->
                        <tr class="cell_searchtitle HideSearchConditionNotPC">
                            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_TABLET Then%>
                                <td width="100%" colspan="4" align="right" style="padding:5px 5px 5px 5px;">
                            <%Else%>
                                <td width="100%" colspan="2" align="right" style="padding:5px 5px 5px 5px;">
                            <%End If%>
                                <table>
                                <tr>
                                    <td>
                                        <table width="100px" class="tblSearchBtn" id="idSearch">
                                        <tr>
                                            <td><img src="<%=G_CON_IMG_ICON_MARK_SEARCH%>" name="imgCmdSearch"></td>
                                            <td>検　索</td>
                                        </tr>
                                        </table>
                                    </td>
                                    <%If apintReqTuikaHatchuKubun = P_CON_TUIKA_HATCHU_KUBUN_NORMAL Then 
                                      '※『発注済検索』は通常発注時のみ表示%>
                                        <td>
                                            <table width="100px" class="tblSearchBtn" id="idOrderEnteredSearch">
                                            <tr>
                                                <td><img src="<%=G_CON_IMG_ICON_MARK_SEARCH%>"></td>
                                                <td>発注済検索</td>
                                            </tr>
                                            </table>
                                        </td>
                                    <%End If %>
                                </tr>
                                </table>
                            </td>
                        </tr>
                    <%End If%>
	            </table>
            </td>
            <td style="vertical-align:top">
<!--全項目表示-->
                <%If apHyojiKensakuKomoku_ExistsFlag Then%>
                    <img src=" <%= G_CON_IMG_BTN_ALL_DISPLAY %> " id='idAllDisplay' alt='全項目表示' class='img_button' style="display:none;" />
                <%End If %>
            </td>
        </tr>
    </table>
	
	<input type="hidden" id="hidBumonCDExistFlg"            value="<%cwStr(apBumonCDExistFlg)%>" /> <!--検索可能な部門の存在確認用hidden値 0:部門なし 1:部門あり-->
	<input type="hidden" id="hidKensakuMode"/>                                                      <!--検索後か確認用hidden値 0:検索前 1:検索後-->
	<input type="hidden" id="hidZenBumonFlg"                value="<% cwStr(apintReqZenBumonFlag)%>">
	<input type="hidden" id="lngTenpoCD"                    value="<%cwStr(apTenpoIdx)%>">

	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%cwStr(apintReqTenpoCd) %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'発注支援関連項目 %>
	<input type="hidden" id='hidTanaoroshiDate'              value='<%=apstrTanaoroshiDate %>' />
    <input type="hidden" id='hidUriageShukkoDate'            value='<%=apstrUriageShukkoDate %>' />
	<input type="hidden" id='hidHatchuAmountPatternKubun'    value='<%=apintHatchuAmountPatternKubun %>' />
    <input type="hidden" id='hidHatchuSupportCompositeKubun' value='<%=apintHatchuSupportCompositeKubun %>' />
    <input type="hidden" id='hidHatchuSupportCalculateKubun' value='<%=apintHatchuSupportCalculateKubun %>' />
    <input type="hidden" id='hidHatchuSupportFloorFlag'      value='<%=apintHatchuSupportFloorFlag %>' />
    <input type="hidden" id='hidHatchuSupportYouhiKubun'     value='<%=apintHatchuSupportYouhiKubun %>' />
    <input type="hidden" id='hidHacchuSupportUriageShukkoMishoriKamiKubun' value='<%=apintHacchuSupportUriageShukkoMishoriKamiKubun %>' />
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
' 明細表示部
'--------------------------------------------------
%>
<% If apblnConst_DebugMode Then %>
【prototype】▼明細表示部DIV▼<br>
<% End If %>

</div><!--固定エリア終了-->
<div id="divMeisai">
</div>

<!--アクションログ出力用ダミー項目-->
<div id='idDummyForActionLog'></div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'オーダーブック追加レイヤ%>
<div id="idLayer_OrderBookAdd" class="PopupWrapper">
    <div class="left">
        <span class="Layer_Arrow">>></span>
        <span class="Layer_Title">オーダーブック(食材指定)</span>
    </div>
    <div class="right">
        <img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button PopupCloser">
    </div>
    <div class="divKensakuFrameTHF020" style="clear:both;">
        <div>
            <span class="Layer_Shokuzai">
                食材：[<span id='idLayer_OrderBookAdd_ShokuzaiCD'>
                       </span>] 
                       <span id='idLayer_OrderBookAdd_ShokuzaiMeisho'>
                       </span>
            </span>
        </div>
	    <div id="idLayer_OrderBookAddMeisai" style="margin-top: 10px;">
	    </div>
    </div>
</div>

<%
'--------------------------------------------------
' 発注コメント部
'--------------------------------------------------
%>
<%select case cfGetDeviceTypeWithoutOS%>
<%case G_CON_DEVICE_PC%>
<%'■■■PC■■■%>
<div id="idCommentLayer" class="PopupWrapper common_search_background" style="width: 900px;">
	<div style="margin-top: 15px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
		<div class="divTitleBox1">
			<div class="divTitleBox2">
				<div class="divTitleBox3" style="float: left;">発注コメント入力</div>
			</div>
		</div>
	</div>
	<div id="idCommentLayerMeisai" style="margin-top:60px;margin-bottom:20px;">
	</div>
<%case G_CON_DEVICE_TABLET%>
<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
<div id="idCommentLayer" class="PopupWrapper common_search_background" style="width: 90%;">
	<div id="idCommentLayerMeisai" style="margin-top: 5px;">
	</div>
<%case G_CON_DEVICE_SMARTPHONE%>
<%'■■■ｽﾏﾎ■■■%>
<div id="idCommentLayer" class="PopupWrapper common_search_background" style="width: 95%;">
	<div id="idCommentLayerMeisai" style="margin-top: 5px;">
	</div>
<%end select%>

	<div id="divCommentUpdate" style="display:none;">
	</div>
</div>
<input type="hidden" id='hidCommentCreateDateTime' />                             <!--[WH_発注ｺﾒﾝﾄF]作成日時-->



<%
'商品情報表示レイヤー用
Call csCreate_SafetyFoodInfoLayer_Html(True,cfGetDeviceTypeWithoutOS())

'仕入先検索レイヤー用
Call csCreateShiiresaki_thf020_SearchLayerHtml_Param(False)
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
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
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
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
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

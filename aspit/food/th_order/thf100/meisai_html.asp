<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 変数の整理・処理の整理と仕入先グループマスタ遷移対応、仕入先グループセレクト追加対応、部門選択対応 by 吉村
'*              : Rev 18.5.21 No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
Dim X_CON_MIN_YEAR
Dim X_CON_MAX_YEAR
Dim xIdx
    X_CON_MIN_YEAR = CLng(cfYear(apstrReqHatchuSoteibi))
    X_CON_MAX_YEAR = CLng(cfYear(apstrReqHatchuSoteibi)) + 1
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
	<%Select Case cfGetDeviceTypeWithoutOS()
	Case G_CON_DEVICE_PC%>
	<%'■■■PC■■■%>
	<form name="frmKensaku" id="frmKensaku">
	<div id="divKensakuContainer" class="FixedArea" style="margin-left: 10px; top: 166px;">
		<div id="divKensaku" class="divKensakuFrame nodisp" style="width:940px; margin-bottom: 10px;">
			<table width="100%" class="tbl_radius tbl_shadow">
		        <tr>
		            <td>
			            <table width="910" class="tbl_radius tbl_shadow">
				            <tr class="HideSearchCondition">
					            <td class="cell_header" width="105px">
									<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuOrderSouteiDay')">
						           		発注想定日
									</span>
					            </td>
					            <td class="cell_field" width="350px">
			                        <%=afFormatDateNengappiYoubi(CDate(apstrReqHatchuSoteibi)) %>
					            </td>
								<td class="cell_header" width="105px">
									<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'HacchuKitenDay')">
										基点日
									</span>
								</td>
								<td class="cell_field" width="350px">
									<!-- 年 -->
									<select size="1" id="idKitenYear" name="selKitenYear" class="selNum5" onchange="afGetYoubi();">
                                        <% Call csMakeNumberList(X_CON_MIN_YEAR, X_CON_MAX_YEAR + 1, 4, cfYear(apstrReqHatchuSoteibi), Null) %>
									</select>	年
										
									<!--月-->
									<select size="1" id="idKitenMonth" name="selKitenMonth" class="selNum3" onchange="afGetYoubi();">
                                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrReqHatchuSoteibi), Null) %>
									</select>	月
										
									<!--日-->
									<select size="1" id="idKitenDay" name="selKitenDay" class="selNum3" onchange="afGetYoubi();">
                                        <% Call csMakeNumberList(1, 31, 2, cfDay(apstrReqHatchuSoteibi), Null) %>
									</select>	日
									
									<!--曜日-->
									<span id="idKitenYoubi"></span>&nbsp;
									
									<!-- カレンダー -->
									<img id="idCalenderKitenbi" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
										onclick="csSetCalender('idKitenYear', 'idKitenMonth', 'idKitenDay', '基点日', '', afGetYoubi, '<%= X_CON_MIN_YEAR %>', '<%= X_CON_MAX_YEAR %>', 200, 100);">
								</td>
				            </tr>
				            <tr class="HideSearchCondition">
					            <td class="cell_header">
						            店舗名
					            </td>
					            <td class="cell_field">
			                         <%=apstrReqTenpoMeisho%>
					            </td>
					            <td class="cell_header">
						            部門名
					            </td>
					            <td class="cell_field">
                                    <% If apblnBumonIsEditable Then %>
                                    <select id="lngBumon" class="sel_100per">
                                    </select>
                                    <input type="hidden" id="lngBumon_InitValue"    value="<% cwStr(apintReqBumonCd) %>">
                                    <input type="hidden" id="lngBumon_FlagNoSelect" value="1">
                                    <input type="hidden" id="lngBumon_ValueType"    value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
                                    <input type="hidden" id="lngBumon_ValueKigyoCd" value="<% cwStr(aplngLogonKigyoCd) %>">
                                    <input type="hidden" id="lngBumon_ValueTenpoCd" value="<% cwStr(apintReqTenpoCd) %>">
                                    <% Else %>
                                    全部門
                                    <% End If %>
					            </td>
				            </tr>
				            <tr class="HideSearchCondition">
					            <td class="cell_header">
						            科目指定
					            </td>
					            <td class="cell_field" style="font-weight:bold;">
			                         <span style="color:red"><%=apstrReqShiteiKamokuMeisho%>&nbsp;</span>
					            </td>
					            <td class="cell_header">
						            明細初期表示
					            </td>
					            <td class="cell_field">
					            	<label for="chkMeisaiSyokiHyoji">
										<input type="checkbox" id="chkMeisaiSyokiHyoji"/>
										初期表示しない
			                        </label>
					            </td>
				            </tr>
                            <% If apblnShowHacchuShiiresakiGroup Then %>
                            <tr>
                                <td class="cell_header">
                                    仕入先グループ
                                </td>
                                <td class="cell_field" style="padding: 3px;" colspan="3">
                                    <select id="lngHacchuShiiresakiGroup" class="sel_100per">
                                    </select>
                                    <input type="hidden" id="lngHacchuShiiresakiGroup_InitValue"    value="0">
                                    <input type="hidden" id="lngHacchuShiiresakiGroup_FlagNoSelect" value="1">
                                    <input type="hidden" id="lngHacchuShiiresakiGroup_ValueKigyoCd" value="<% cwStr(aplngLogonKigyoCd) %>">
                                    <input type="hidden" id="lngHacchuShiiresakiGroup_ValueTenpoCd" value="<% cwStr(apintReqTenpoCd) %>">
                                </td>
                            </tr>
                            <% End If %>
							<tr>
					            <td class="cell_header_search Shiiresaki_thf020_SearchAreaOpener">
						            仕入先名
						            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
						            <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
						            <input type="hidden" class="LayerTop"  value="" />
						            <input type="hidden" class="LayerLeft" value="350" />
					            </td>
					            <td class="cell_field" style="padding: 3px;">
						            <select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per WaitTarget">
						            </select>
                                    <input type="hidden" id="idShiiresakiSelector_InitValue"                 value="0">
                                    <input type="hidden" id="idShiiresakiSelector_FlagNoSelect"              value="1">
                                    <input type="hidden" id="idShiiresakiSelector_DataType"                  value="<% cwStr(G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL) %>">
                                    <input type="hidden" id="idShiiresakiSelector_IdShiiresakiGroupSelect"   value="lngHacchuShiiresakiGroup">
                                    <input type="hidden" id="idShiiresakiSelector_FlagKeepSelected"          value="0">
						            <input type="hidden" id="idShiiresakiSelector_TenpoCD"                   value="<% cwStr(apintReqTenpoCd) %>">
						            <input type="hidden" id="idShiiresakiSelector_Kijunbi"                   value="<% cwStr(apstrReqHatchuSoteibi) %>">
					            	<input type="hidden" id="idShiiresakiSelector_WorkCreateDateTime_THF100" value="">
					            </td>
						        <td class="cell_header">
						            配送パターン
						        </td>
						        <td class="cell_field" style="padding: 3px;">
						            <select id="idHaisoPatternSelector" name="selHaisoPattern" class="sel_100per WaitTarget">
						            </select>
						            <input type="hidden" id="idHaisoPatternSelector_InitValue"          value="0">
						            <input type="hidden" id="idHaisoPatternSelector_FlagNoSelect"       value="1">
						            <input type="hidden" id="idHaisoPatternSelector_NoSelectLabelType"  value="0">
						            <input type="hidden" id="idHaisoPatternSelector_ValueType"          value="<% = G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
						            <input type="hidden" id="idHaisoPatternSelector_IdShiiresakiSelect" value="idShiiresakiSelector">
						            <input type="hidden" id="idHaisoPatternSelector_FlagKeepSelected"   value="0">
						            <input type="hidden" id="idHaisoPatternSelector_KigyoCd"            value="<%=Session("wk_ComCd")%>">
						            <input type="hidden" id="idHaisoPatternSelector_TenpoCd"            value="<%=apintReqTenpoCd%>">
						            <input type="hidden" id="idHaisoPatternSelector_ShiiresakiCd"       value="">
						            <input type="hidden" id="idHaisoPatternSelector_CreateDate"         value="">
						            <input type="hidden" id="idHaisoPatternSelector_HacchuDate"         value="">
						            <input type="hidden" id="idHaisoPatternSelector_HacchuSoutei"       value="<%=apstrReqHatchuSoteibi%>">
						        </td>
						    </tr>
					    </table>
				    </td>
				</tr>
			</table>
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgSearchReset" class="img_button img_right" style="margin-top: 10px;"
			 alt="入力リセット" />
		</div>
	</div>
        <%Case G_CON_DEVICE_TABLET%>
		<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
	<form method="post" target="_top" name="frmKensaku" id="frmKensaku" onsubmit="return false;">
		<div id="divKensaku" style="height:auto; border-style:none;">
			<div class="global-main">
				<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
				<%'▼検索▼▼%>
				<tr>
					<td>
					<div id="divKensaku">
						<table class="tbl_radius kensakuJyokenChange" width="100%" border="0" cellspacing="0" cellpadding="0">
						<tr style="height:26px;">
							<td width="35px" align="center">
								<button class="disabledSwitchBtn" onclick="disabledSwitch();" id="btnYajirushi" name="btnYajirushi">
									<span id="fontYajirushi">▼</span>
								</button>
							</td>
							<td align="left"><span onclick="disabledSwitch();" style="padding:3px;" class="FontLarge">&nbsp;&nbsp;条件を変えて再検索</span></td>
						</tr>
						<tr>
							<td colspan="2">
							<div id="divKensakuInput" style="display:none;">
								<table align="center" width="95%" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td colspan="2"><hr size="1"></td>
								</tr>
								<tr>
									<td align="center" colspan="2">
									<table align="center" class="tbl_radius tbl_border" width="100%" cellpadding="0" cellspacing="0" style="white-space:nowrap;">
									<tr>
									    <td class="cell_header" width="90px">
									        表示件数
									    </td>
									    <td class="cell_field" width="34%">
									        <select style="width:60%;" id="selMeisai_MaxCount">
									        <% For xIdx = 0 To UBound(aparrMaxCount) %>
										        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(cfRequestToCLng("selMeisai_MaxCount",10), aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
									        <% Next %>
									        </select>&nbsp;&nbsp;件
									    </td>
									    <td class="cell_header" width="97px">
									        基点日
									    </td>
									    <td class="cell_field" width="*">
											<!--年-->
											<select id="idKitenYear" name="selKitenYear" style="width:75px;" onchange="afGetYoubi();">
                                                <% Call csMakeNumberList(X_CON_MIN_YEAR, X_CON_MAX_YEAR + 1, 4, cfYear(apstrReqHatchuSoteibi), Null) %>
											</select>
											<!--月-->
											<select id="idKitenMonth" name="selKitenMonth" style="width:60px;" onchange="afGetYoubi();">
                                                <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrReqHatchuSoteibi), Null) %>
											</select>
											<!--日-->
											<select id="idKitenDay" name="selKitenDay" style="width:60px;" onchange="afGetYoubi();">
                                                <% Call csMakeNumberList(1, 31, 2, cfDay(apstrReqHatchuSoteibi), Null) %>
											</select>
											<span id="idKitenYoubi"></span>
											<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender"
											 onclick="csSetCalender('idKitenYear', 'idKitenMonth', 'idKitenDay', '基点日', '', afGetYoubi, '<%= X_CON_MIN_YEAR %>', '<%= X_CON_MAX_YEAR %>', 200, 100);">
									    </td>
									</tr>
                                    <tr>
                                        <td class="cell_header">
                                            部門名
                                        </td>
                                        <td class="cell_field" colspan="3">
                                            <% If apblnBumonIsEditable Then %>
                                            <select id="lngBumon" class="sel_100per">
                                            </select>
                                            <input type="hidden" id="lngBumon_InitValue"    value="<% cwStr(apintReqBumonCd) %>">
                                            <input type="hidden" id="lngBumon_FlagNoSelect" value="1">
                                            <input type="hidden" id="lngBumon_ValueType"    value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
                                            <input type="hidden" id="lngBumon_ValueKigyoCd" value="<% cwStr(aplngLogonKigyoCd) %>">
                                            <input type="hidden" id="lngBumon_ValueTenpoCd" value="<% cwStr(apintReqTenpoCd) %>">
                                            <% Else %>
                                            全部門
                                            <% End If %>
                                        </td>
                                    </tr>
                                    <% If apblnShowHacchuShiiresakiGroup Then %>
                                    <tr>
                                        <td class="cell_header">
                                            仕入先グループ
                                        </td>
                                        <td class="cell_field" style="padding: 3px;" colspan="3">
                                            <select id="lngHacchuShiiresakiGroup" class="sel_100per">
                                            </select>
                                            <input type="hidden" id="lngHacchuShiiresakiGroup_InitValue"    value="0">
                                            <input type="hidden" id="lngHacchuShiiresakiGroup_FlagNoSelect" value="1">
                                            <input type="hidden" id="lngHacchuShiiresakiGroup_ValueKigyoCd" value="<% cwStr(aplngLogonKigyoCd) %>">
                                            <input type="hidden" id="lngHacchuShiiresakiGroup_ValueTenpoCd" value="<% cwStr(apintReqTenpoCd) %>">
                                        </td>
                                    </tr>
                                    <% End If %>
									<tr>
									    <td class="cell_header_search Shiiresaki_thf020_SearchAreaOpener" width="90px">
									        仕入先名
								            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
								            <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
								            <input type="hidden" class="LayerTop"  value="" />
								            <input type="hidden" class="LayerLeft" value="350" />
									    </td>
									    <td class="cell_field" width="34%">
								            <select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per WaitTarget">
								            </select>
                                            <input type="hidden" id="idShiiresakiSelector_IdShiiresakiGroupSelect" value="lngHacchuShiiresakiGroup">
								            <input type="hidden" id="idShiiresakiSelector_TenpoCD"       value="<%=apintReqTenpoCd%>">
								            <input type="hidden" id="idShiiresakiSelector_Kijunbi"       value="<%=apstrReqHatchuSoteibi%>">
							            	<input type="hidden" id="idShiiresakiSelector_WorkCreateDateTime_THF100" value="">
									    </td>
									    <td class="cell_header" width="97px">
									        配送パターン
									    </td>
									    <td class="cell_field" width="*">
								            <select id="idHaisoPatternSelector" name="selHaisoPattern" class="sel_100per WaitTarget">
								            </select>
								            <input type="hidden" id="idHaisoPatternSelector_InitValue"          value="0">
								            <input type="hidden" id="idHaisoPatternSelector_FlagNoSelect"       value="1">
								            <input type="hidden" id="idHaisoPatternSelector_NoSelectLabelType"  value="0">
								            <input type="hidden" id="idHaisoPatternSelector_ValueType"          value="<% = G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
								            <input type="hidden" id="idHaisoPatternSelector_IdShiiresakiSelect" value="idShiiresakiSelector">
								            <input type="hidden" id="idHaisoPatternSelector_FlagKeepSelected"   value="0">
								            <input type="hidden" id="idHaisoPatternSelector_KigyoCd"            value="<%=Session("wk_ComCd")%>">
								            <input type="hidden" id="idHaisoPatternSelector_TenpoCd"            value="<%=apintReqTenpoCd%>">
								            <input type="hidden" id="idHaisoPatternSelector_ShiiresakiCd"       value="">
								            <input type="hidden" id="idHaisoPatternSelector_CreateDate"         value="">
								            <input type="hidden" id="idHaisoPatternSelector_HacchuDate"         value="">
								            <input type="hidden" id="idHaisoPatternSelector_HacchuSoutei" >
						            	</td>
									</tr>
									<tr>
									    <td class="cell_header" width="90px">
									        初期表示
									    </td>
									    <td class="cell_field" width="*" colspan="3">
							            	<label for="chkMeisaiSyokiHyoji">
												<input type="checkbox" id="chkMeisaiSyokiHyoji"/>
												明細初期表示しない
					                        </label>
						            	</td>
									</tr>
									</table>
									</td>
								</tr>
								<%'検索情報%>
								<tr>
									<td align="center" colspan="2">
										<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
										<tr>
											<td align="left" width="10%" nowrap>店舗名</td>
											<td align="left" width="3%">：</td>
											<td align="left" width="36%"><%=apstrReqTenpoMeisho%></td>
											<td align="left" width="10%" nowrap>発注日</td>
											<td align="left" width="3%">：</td>
											<td align="left" width="36%"><span style="color:red"><%=afFormatDateNengappiYoubi(CDate(apstrHachubi))%></span></td>
										</tr>
										<tr>
											<td align="left" width="10%" nowrap>科目指定</td>
											<td align="left" width="3%">：</td>
											<td align="left" width="*" style="font-weight:bold;color:red"><%=apstrReqShiteiKamokuMeisho%></td>
											<td align="left" width="10%" nowrap>発注想定日</td>
											<td align="left" width="3%">：</td>
											<td align="left" width="36%"><%=afFormatDateNengappiYoubi(CDate(apstrReqHatchuSoteibi))%></td>
										</tr>
										</table>
									</td>
								</tr>
								<tr>
									<td colspan="2"><hr size="1"></td>
								</tr>
								<tr>
									<td>&nbsp;</td>
									<td width="100px" align="right">
									    <table width="100px" class="tblSearchBtn" id="idSearchButton">
		                                <tr>
		                                    <td><img src="../images/tablet/megane.png"></td>
		                                    <td>検  索</td>
		                                </tr>
		                                </table>
									</td>
								</tr>
								</table>
							</div>
							</td>
						</tr>
						</table>
					</div>
					</td>
				</tr>
			</table>
		</div>
	</div>
        <%Case G_CON_DEVICE_SMARTPHONE%>
		<%'■■■ｽﾏﾎ■■■%>
	<form method="post" target="_top" name="frmKensaku" id="frmKensaku" onsubmit="return false;">
		<div style="height:auto; border-style:none;">
			<div class="global-main">
			<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
				<%'▼検索▼▼%>
				<tr>
					<td>
					<div id="divKensaku">
						<table class="tbl_radius kensakuJyokenChange" border="0" cellspacing="0" cellpadding="0">
						<tr style="height:26px;">
							<td width="35px" align="center">
								<button class="disabledSwitchBtn" onclick="disabledSwitch();" id="btnYajirushi" name="btnYajirushi">
									<span id="fontYajirushi">▼</span>
								</button>
							</td>
							<td align="left"><span onclick="disabledSwitch();" style="padding:3px;" class="FontLarge">&nbsp;&nbsp;条件を変えて再検索</span></td>
						</tr>
						<tr>
							<td colspan="2">
							<div id="divKensakuInput" style="display:none;">
								<table align="center" width="95%" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td colspan="2"><hr size="1"></td>
								</tr>
								<tr>
								    <td class="cell_header" width="66px">
								        表示件数
								    </td>
								    <td class="cell_field" width="*">
								        <select style="width:50%;" id="selMeisai_MaxCount">
								        <% For xIdx = 0 To UBound(aparrMaxCount) %>
									        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(cfRequestToCLng("selMeisai_MaxCount",10), aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
								        <% Next %>
								        </select>&nbsp;&nbsp;件
								    </td>
								</tr>
								<tr>
								    <td class="cell_header">
								        基点日
								    </td>
								    <td class="cell_field">
										<!--年-->
										<select id="idKitenYear" name="selKitenYear" style="width:75px;" onchange="afGetYoubi();">
                                            <% Call csMakeNumberList(X_CON_MIN_YEAR, X_CON_MAX_YEAR + 1, 4, cfYear(apstrReqHatchuSoteibi), Null) %>
										</select>
										<!--月-->
										<select id="idKitenMonth" name="selKitenMonth" style="width:60px;" onchange="afGetYoubi();">
                                            <% Call csMakeNumberList(1, 12, 2, cfMonth(apstrReqHatchuSoteibi), Null) %>
										</select>
										<!--日-->
										<select id="idKitenDay" name="selKitenDay" style="width:60px;" onchange="afGetYoubi();">
                                            <% Call csMakeNumberList(1, 31, 2, cfDay(apstrReqHatchuSoteibi), Null) %>
										</select>
										<span id="idKitenYoubi"></span>
										<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender"
										 onclick="csSetCalender('idKitenYear', 'idKitenMonth', 'idKitenDay', '基点日', '', afGetYoubi, '<%= X_CON_MIN_YEAR %>', '<%= X_CON_MAX_YEAR %>');">
								    </td>
								</tr>
                                <tr>
                                    <td class="cell_header">
                                        部門名
                                    </td>
                                    <td class="cell_field" colspan="3">
                                        <% If apblnBumonIsEditable Then %>
                                        <select id="lngBumon" class="sel_100per">
                                        </select>
                                        <input type="hidden" id="lngBumon_InitValue"    value="<% cwStr(apintReqBumonCd) %>">
                                        <input type="hidden" id="lngBumon_FlagNoSelect" value="1">
                                        <input type="hidden" id="lngBumon_ValueType"    value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
                                        <input type="hidden" id="lngBumon_ValueKigyoCd" value="<% cwStr(aplngLogonKigyoCd) %>">
                                        <input type="hidden" id="lngBumon_ValueTenpoCd" value="<% cwStr(apintReqTenpoCd) %>">
                                        <% Else %>
                                        全部門
                                        <% End If %>
                                    </td>
                                </tr>
                                <% If apblnShowHacchuShiiresakiGroup Then %>
                                <tr>
                                    <td class="cell_header">
                                        仕入先グループ
                                    </td>
                                    <td class="cell_field" style="padding: 3px;" colspan="3">
                                        <select id="lngHacchuShiiresakiGroup" class="sel_100per">
                                        </select>
                                        <input type="hidden" id="lngHacchuShiiresakiGroup_InitValue"    value="0">
                                        <input type="hidden" id="lngHacchuShiiresakiGroup_FlagNoSelect" value="1">
                                        <input type="hidden" id="lngHacchuShiiresakiGroup_ValueKigyoCd" value="<% cwStr(aplngLogonKigyoCd) %>">
                                        <input type="hidden" id="lngHacchuShiiresakiGroup_ValueTenpoCd" value="<% cwStr(apintReqTenpoCd) %>">
                                    </td>
                                </tr>
                                <% End If %>
								<tr>
								    <td class="cell_header_search Shiiresaki_thf020_SearchAreaOpener" style="cursor:pointer;">
								        仕入先名
							            <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
							            <input type="hidden" class="Id_SelectBox" value="idShiiresakiSelector" />
							            <input type="hidden" class="LayerTop"  value="" />
							            <input type="hidden" class="LayerLeft" value="" />
								    </td>
								    <td class="cell_field" width="*">
							            <select id="idShiiresakiSelector" name="selShiiresaki" class="sel_100per WaitTarget">
							            </select>
                                        <input type="hidden" id="idShiiresakiSelector_IdShiiresakiGroupSelect" value="lngHacchuShiiresakiGroup">
							            <input type="hidden" id="idShiiresakiSelector_TenpoCD"       value="<%=apintReqTenpoCd%>">
							            <input type="hidden" id="idShiiresakiSelector_Kijunbi"       value="<%=apstrReqHatchuSoteibi%>">
						            	<input type="hidden" id="idShiiresakiSelector_WorkCreateDateTime_THF100" value="">
								    </td>
								</tr>
								<tr>
								    <td class="cell_header">
								        配送パターン
								    </td>
								    <td class="cell_field" width="*">
							            <select id="idHaisoPatternSelector" name="selHaisoPattern" class="sel_100per  WaitTarget">
							            </select>
							            <input type="hidden" id="idHaisoPatternSelector_InitValue"          value="0">
							            <input type="hidden" id="idHaisoPatternSelector_FlagNoSelect"       value="1">
							            <input type="hidden" id="idHaisoPatternSelector_NoSelectLabelType"  value="0">
							            <input type="hidden" id="idHaisoPatternSelector_ValueType"          value="<% = G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
							            <input type="hidden" id="idHaisoPatternSelector_IdShiiresakiSelect" value="idShiiresakiSelector">
							            <input type="hidden" id="idHaisoPatternSelector_FlagKeepSelected"   value="0">
							            <input type="hidden" id="idHaisoPatternSelector_KigyoCd"            value="<%=Session("wk_ComCd")%>">
							            <input type="hidden" id="idHaisoPatternSelector_TenpoCd"            value="<%=apintReqTenpoCd%>">
							            <input type="hidden" id="idHaisoPatternSelector_ShiiresakiCd"       value="">
							            <input type="hidden" id="idHaisoPatternSelector_CreateDate"         value="">
							            <input type="hidden" id="idHaisoPatternSelector_HacchuDate"         value="">
							            <input type="hidden" id="idHaisoPatternSelector_HacchuSoutei" >
					            	</td>
								</tr>
								<tr>
								    <td class="cell_header">
								        初期表示
								    </td>
								    <td class="cell_field" width="*">
						            	<label for="chkMeisaiSyokiHyoji">
											<input type="checkbox" id="chkMeisaiSyokiHyoji"/>
											明細初期表示しない
				                        </label>
					            	</td>
								</tr>
								<%'検索情報%>
								<tr>
									<td align="center" colspan="2">
										<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
										<tr>
											<td align="left" width="80px">発注日</td>
											<td align="left" width="5px">：</td>
											<td align="left" width="*"><span style="color:red"><%=afFormatDateNengappiYoubi(CDate(apstrHachubi))%></span></td>
										</tr>
										<tr>
											<td align="left" width="80px">発注想定日</td>
											<td align="left" width="5px">：</td>
											<td align="left" width="*"><%=afFormatDateNengappiYoubi(CDate(apstrReqHatchuSoteibi))%></td>
										</tr>
										<tr>
											<td align="left" width="80px">店舗名</td>
											<td align="left" width="5px">：</td>
											<td align="left" width="*"><%=apstrReqTenpoMeisho%></td>
										</tr>
										<tr>
											<td align="left" width="80px">科目指定</td>
											<td align="left" width="5px">：</td>
											<td align="left" width="*" style="font-weight:bold;color:red"><%=apstrReqShiteiKamokuMeisho%></td>
										</tr>
										</table>
									</td>
								</tr>
								<tr>
									<td colspan="2"><hr size="1"></td>
								</tr>
								<tr>
									<td>&nbsp;</td>
									<td align="right">
									    <table width="100px" class="tblSearchBtn" id="idSearchButton">
		                                <tr>
		                                    <td><img src="../images/tablet/megane.png"></td>
		                                    <td>検  索</td>
		                                </tr>
		                                </table>
									</td>
								</tr>
								</table>
							</div>
							</td>
						</tr>
						</table>
					</div>
					</td>
				</tr>
			</table>
		</div>
	</div>
    <%End Select%>

	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
</form>

<%If Right(SESSION("PROCID"), 1) = "p" Then%>
<form name="frmTransition" action="<%=LOAD_MAPPATH_2%>/food/hacchu/thf020" target="_self" method="post">
    <input type="hidden" id="hidAspSessionId"                     name="hidAspSessionId"                     value="<%=Session.SessionID%>">
<%Else %>
<form name="frmTransition" action="../thf020/default.asp" target="_self" method="post">
<%End If %>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" id="hidTenpoCD"                          name="hidTenpoCD"                          value="<%=apintReqTenpoCd%>">
    <input type="hidden" id="hidTenpoMeisho"                      name="hidTenpoMeisho"                      value="<%=apstrReqTenpoMeisho%>">
    <input type="hidden" id="hidBumonCD"                          name="hidBumonCD"                          value="<%=apintReqBumonCd%>">
    <input type="hidden" id="hidBumonCDChangedFlg"                name="hidBumonCDChangedFlg"                value="<%=apintReqBumonCdChangedFlg%>">
    <input type="hidden" id="hidZenBumonFlag"                     name="hidZenBumonFlag"                     value="<%=apintReqZenBumonFlag%>">
    <input type="hidden" id="hidBumonMeisho"                      name="hidBumonMeisho"                      value="<%=Request("hidBumonMeisho")%>">
    <input type="hidden" id="hidHatchuBunruiShubetsu"             name="hidHatchuBunruiShubetsu"             value="<%=apintReqHatchuBunruiShubetsu%>">
    <input type="hidden" id="hidHatchuBunruiCD"                   name="hidHatchuBunruiCD"                   value="<%=apstrReqHatchuBunruiCD%>">
    <input type="hidden" id="hidZenshuJissekiHyojiKubun"          name="hidZenshuJissekiHyojiKubun"          value="<%=apintReqZenshuJissekiHyojiKubun%>">
    <input type="hidden" id="hidJidoHyojiKubun"                   name="hidJidoHyojiKubun"                   value="<%=apintReqJidoHyojiKubun%>">
    <input type="hidden" id="hidHyojiJun"                         name="hidHyojiJun"                         value="<%=apintReqHyojijun%>">
    <input type="hidden" id="hidHatchuSoteibi"                    name="hidHatchuSoteibi"                    value="<%=apstrReqHatchuSoteibi%>">
    <input type="hidden" id="hidShiteiKamokuCD"                   name="hidShiteiKamokuCD"                   value="<%=apintReqShiteiKamokuCD%>">
    <input type="hidden" id="hidShiteiKamokuMeisho"               name="hidShiteiKamokuMeisho"               value="<%=apstrReqShiteiKamokuMeisho%>">
    <input type="hidden" id="hidKensakuHyojiKubun_HatchuBunrui"   name="hidKensakuHyojiKubun_HatchuBunrui"   value="<%=apintReqHyojiKensakuKomokuHatchuBunrui%>">
    <input type="hidden" id="hidKensakuHyojiKubun_Shiiresaki"     name="hidKensakuHyojiKubun_Shiiresaki"     value="<%=apintReqHyojiKensakuKomokuShiiresaki%>">
    <input type="hidden" id="hidKensakuHyojiKubun_HaisoPattern"   name="hidKensakuHyojiKubun_HaisoPattern"   value="<%=apintReqHyojiKensakuKomokuHaisoPattern%>">
    <input type="hidden" id="hidKensakuHyojiKubun_Daibunrui"      name="hidKensakuHyojiKubun_Daibunrui"      value="<%=apintReqHyojiKensakuKomokuShokuzaiDaibunrui%>">
    <input type="hidden" id="hidKensakuHyojiKubun_Chubunrui"      name="hidKensakuHyojiKubun_Chubunrui"      value="<%=apintReqHyojiKensakuKomokuShokuzaiChubunrui%>">
    <input type="hidden" id="hidKensakuHyojiKubun_ShokuzaiCD"     name="hidKensakuHyojiKubun_ShokuzaiCD"     value="<%=apintReqHyojiKensakuKomokuShokuzaiCD%>">
    <input type="hidden" id="hidKensakuHyojiKubun_ShokuzaiMeisho" name="hidKensakuHyojiKubun_ShokuzaiMeisho" value="<%=apintReqHyojiKensakuKomokuShokuzaiMeisho%>">
    
    <input type="hidden" id="hidSenimoto"                  name="hidSenimoto">
    <input type="hidden" id="hidSenimoto_Start"            name="hidSenimoto_Start"      value="<%=cfNullToDefault(CStr(Request("hidSenimoto_Start")), CStr(Request("hidSenimoto")))%>">
    <input type="hidden" id="hidNohimbi"                   name="hidNohimbi">
    <input type="hidden" id="hidHaisoKubun"                name="hidHaisoKubun">
    <input type="hidden" id="hidShiiresakiCD"              name="hidShiiresakiCD">
    <input type="hidden" id="hidShiiresakiMeisho"          name="hidShiiresakiMeisho">
    <input type="hidden" id="hidHaisoPatternCD"            name="hidHaisoPatternCD">
    <input type="hidden" id="hidHaisoPatternMeisho"        name="hidHaisoPatternMeisho">
    <input type="hidden" id="hidTuikaHaisoKubun"           name="hidTuikaHaisoKubun">
    <input type="hidden" id="hidWorkCreateDateTime_THF100" name="hidWorkCreateDateTime_THF100">
    <input type="hidden" id="hidBackInfo"                  name="hidBackInfo">
</form>

<%'仕入先グループマスタへ遷移'%>
<form name="formGotoShiiresakiGroupMaster" action="../../../food/tm_order/tmfk60/default.asp" target="_self" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</form>

<%'発注条件設定へ遷移'%>
<%If Right(SESSION("PROCID"), 1) = "p" Then%>
<form name="formGotoOrderConditionSetting" action="../../../food/th_order/thf01p/default.asp" target="_self" method="post">
<%Else %>
<form name="formGotoOrderConditionSetting" action="../../../food/th_order/thf010/default.asp" target="_self" method="post">
<%End If %>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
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
<div id="divMeisai" style="display:none;">
</div>

<div id="divMeisaiUpdate" style="display:none;">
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

<%
Dim xDivReportWidth
select case cfGetDeviceTypeWithoutOS
case G_CON_DEVICE_PC
	xDivReportWidth        = "460px"
case G_CON_DEVICE_TABLET
	xDivReportWidth        = "480px"
case G_CON_DEVICE_SMARTPHONE
	xDivReportWidth        = "95%"
end select
%>
<%if cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then%>
<%'■■■PC■■■%>
<div id="idReportLayer" class="PopupWrapper common_search_background" style="width: <%=xDivReportWidth%>;">
	<div style="margin-top: 15px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3" style="float: left;">画面説明</div>
		</div>
	</div>
	</div>
	<div id="idMeisaiReportLayer" style="margin-top: 60px;margin-bottom: 20px;">
	</div>
</div>
<%else%>
<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
<%'■■■ｽﾏﾎ■■■%>
<div id="idReportLayer" class="PopupWrapper common_search_background" style="width: <%=xDivReportWidth%>;">
	<div style="margin-top: 15px;">
	<div id="idMeisaiReportLayer" style="margin-top: 5px;margin-bottom: 20px;">
	</div>
	</div>
</div>
<%end if%>
<%
'仕入先検索レイヤー用
Call csCreateShiiresaki_thf020_SearchLayerHtml_Param(False)
%>

<%
End Sub
%>

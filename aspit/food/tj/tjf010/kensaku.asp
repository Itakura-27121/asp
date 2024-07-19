<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名: kensaku.asp
'*  機能概要　: 検索画面
'*  備考　　　:
'*  更新履歴　: Rev.11.11.16 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*  　　　　　: Rev.12.9.19  発注コメント機能追加 by tamura
'*	 　　　　 : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*	 　　　　 : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*	 　　　　 : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.7.18  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Dim apintHattyuCommentUseFlg
Dim apintHattyuCommentDisp
Dim apintHacchuKbnFlg
Dim apExistTohoOrderingGroupUseFlg
Dim apExistTohoTradeKigyoFlg
'************************************************************************
'*	関数名	  : asMakehtml_Kensaku 
'*	機能概要  : Html作成
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev.11.11.16 新規作成 by 田坂
'*  　　　　　: Rev.12.9.19  発注コメント機能追加 by tamura
'*	 　　　　 : Rev 13.12.5  複数便、ﾋﾟｯｷﾝｸﾞ日検索対応 by 内田
'*	 　　　　 : Rev 14.8.12  DLフォーマット(配送パターン項目)選択機能追加 by 福岡
'*	 　　　　 : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.7.18  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Sub asMakehtml_Kensaku()

    Dim xSql
	Dim xParameterList
	Dim xIdx
    Dim xstrKitenDay
    Dim xInitcheck
    Dim xNowrap
    
    'ﾄｰﾎｰ発注グループ利用フラグ = 1 の企業仕入先が存在フラグ
    apExistTohoOrderingGroupUseFlg = false

    'トーホー様企業と取引のある仕入先が存在フラグ
    apExistTohoTradeKigyoFlg = false

    Set xParameterList = New ParameterList

    '基点日を取得
    Call cfGetKitenDay_Shiiresaki(Session("wk_ComCD"), cfSetDatetime(), xstrKitenDay, apblnConst_DebugMode)

	'紐付く企業CDが存在するかチェック
	If Not cfIsExsistSKigyoList(Session("wk_ComCD"), Session("wk_BrcCD"), 1, True) Then
		Call asErrorHTML(P_CON_ERR_NOKIGYO)
		Exit Sub
	End If
	
	'発注コメント使用可否取得
	If Not afGetHattyuCommentUseFlg() Then
		Call asErrorHTML(P_CON_ERR_INIT_PROC)
		Exit Sub
	End If
	
	'発注区分対象使用可否 取得
	If Not afGetHacchuKbnTaishoUseFlg() Then
		Call asErrorHTML(P_CON_ERR_INIT_PROC)
		Exit Sub
	End If
	Call csCreateEigyoshoSearchLayerHtml_Shiiresaki(False)

	If cfConnectDatabase Then
		'営業所無しユーザ全営業所操作フラグの取得
		If Not selectExistAllEigyoshoControlFlg() Then
			apintDefault_ErrCd = 99
			Exit Sub
		End If

		'ﾄｰﾎｰ発注グループ利用フラグ = 1 の企業仕入先が存在フラグの取得
		If Not selectExistTohoOrderingGroupUseFlg() Then
			apintDefault_ErrCd = 99
			Exit Sub
		End If

		'トーホー様企業と取引のある仕入先が存在フラグの取得
		If Not selectExistTohoTradeKigyoFlg() Then
			apintDefault_ErrCd = 99
			Exit Sub
		End If

		'DB接続解除
		Call cfCloseDatabase
    Else
        apintDefault_ErrCd = 99
    End If

    xNowrap = ""
    If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE Then
        xNowrap = "nowrap"
    End If


%>
<form name="frmKensaku" id="idFrmKensaku" action="ajax.asp" method="post" target="_self">
<%Select Case cfGetDeviceTypeWithoutOS
  Case G_CON_DEVICE_PC%>
	<div id="divKensaku" class="divKensakuFrame" style=width:<%= P_CON_SEARCH_CONDITION_WIDTH%>;>
<%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
	<div id="divKensaku">
<%End Select%>
	<table style="width:100%">
		<tr>
			<td>
				<table style="width:100%" class="tbl_radius tbl_shadow tbl_border">
					<tbody>
<%						Select Case cfGetDeviceTypeWithoutOS%>
<%						Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
							<tr class="cell_searchtitle">
								<td colspan="5" align="center">検索条件</td>
							</tr>
<%						End Select%>
						<tr>
							<td class="cell_header" <%=xNowrap%>>出力単位</td>
							<td class="cell_field" colspan=3>
								<input type="radio" value="1" name="rdoShuturyokuTanni" id="rdoShuturyokuTanni_1" checked>
									<label for="rdoShuturyokuTanni_1">企業別受注状況</label>
                                <%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE Then%>
                                    <br />
                                <%End If%>
								<input type="radio" value="2" name="rdoShuturyokuTanni" id="rdoShuturyokuTanni_2">
									<label for="rdoShuturyokuTanni_2">店舗別受注状況</label>
                                <%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE Then%>
                                    <br />
                                <%End If%>
								<input type="radio" value="3" name="rdoShuturyokuTanni" id="rdoShuturyokuTanni_3">
									<label for="rdoShuturyokuTanni_3">受注明細</label>
							</td>
						</tr>
						<% If apEigyoshoResultFlg or apExistTohoOrderingGroupUseFlg Then %>
						<tr>
							<td class="cell_header_search EigyoshoSearchAreaOpener_Shiiresaki">
								営業所名
								<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
								<input type="hidden" class="Id_SelectBox" value="idEigyoshoSelector" />
								<input type="hidden" class="LayerTop"  value="" />
								<input type="hidden" class="LayerLeft" value="" />
							</td>
							<td class="cell_field" style="padding: 3px;" colspan="3">
								<select id="idEigyoshoSelector" class="sel_100per">
								</select>
								<input type="hidden" aspitignore="true" id="idEigyoshoSelector_9999AllAnd0None"  value="1">
								<% If apEigyoshoResultFlg Then %>
									<input type="hidden" aspitignore="true" id="idEigyoshoSelector_InitValue"  value="9999">
								<% Else %>
									<input type="hidden" aspitignore="true" id="idEigyoshoSelector_InitValue"  value="<% = Session("wk_BrcCD") %>">
								<% End If %>
							</td>
						</tr>
						<%End If %>
						<tr>
							<td class="cell_header_search cell_header_searchable SKigyoSearchAreaOpener" style="cursor:pointer;">
								企業名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" alt="企業検索">
							</td>
							<td class="cell_field" colspan=3>
								<select name="selKigyo" id="idSKigyoSelector" size=10 multiple style="width:100%">
								</select>
							</td>
						</tr>
						<tr>
							<td class="cell_header" <%=xNowrap%>>科目名</td>
							<td class="cell_field" colspan=3>
								<select name="selKamoku" id="idSKamokuSelector" style="width:100%">
								</select>
								<input type="hidden" id="idSelect_SKamoku_Mode" name="Select_SKamoku_Mode" value="1">
							</td>
						</tr>
						<tr>
							<td class="cell_header" <%=xNowrap%>>配送パターン名</td>
							<td class="cell_field" colspan=2 style="border-right:none;">
                                <%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC Then%>
    								<select name="selHaiso" id="idShiiresakiHaisouPatternSelector" size=5 multiple  style="width:300px;" disabled>
	                            <%Else%>
    								<select name="selHaiso" id="idShiiresakiHaisouPatternSelector" size=5 multiple  style="width:100%" disabled>
	                            <%End If %>
								</select>
			                    <input type="hidden" id="idShiiresakiHaisouPatternSelector_InitValue"     value="<% = -999 %>">
			                    <input type="hidden" id="idShiiresakiHaisouPatternSelector_FlagNoSelect"  value="<% = 2 %>">
			                    <input type="hidden" id="idShiiresakiHaisouPatternSelector_ValueType"     value="<% = G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE %>">
			                    <input type="hidden" id="idShiiresakiHaisouPatternSelector_IdKigyoSelect" value="idSKigyoSelector">
			                    <input type="hidden" id="idShiiresakiHaisouPatternSelector_CouplingType"  value="<% = G_CON_COUPLING_TYPE_ONE_VALUE_FILTER %>">
			                    <input type="hidden" id="idShiiresakiHaisouPatternSelector_SpecialValueType"   value="<% = G_CON_SPECIAL_VALUE_TYPE_999NOSELECT %>">
			                    <input type="hidden" id="idShiiresakiHaisouPatternSelector_ReferHacchuControl" value="1">
								<input type="hidden" aspitignore="true" id="idShiiresakiHaisouPatternSelector_IdEigyoshoSelect"  value="idEigyoshoSelector">
                                <%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE Then%>
                                    <br />
                	                <input type="radio" name="rdoPageBreak" id="rdoPageBreak_<%=P_CON_PAGE_BREAK_OFF %>"    value="<%=P_CON_PAGE_BREAK_OFF%>" checked ><label for="rdoPageBreak_<%=P_CON_PAGE_BREAK_OFF%>"  >配送ﾊﾟﾀｰﾝごとに改ページしない</label> <br />
	                                <input type="radio" name="rdoPageBreak" id="rdoPageBreak_<%=P_CON_PAGE_BREAK_ON %>"     value="<%=P_CON_PAGE_BREAK_ON%>"          ><label for="rdoPageBreak_<%=P_CON_PAGE_BREAK_ON%>"  >配送ﾊﾟﾀｰﾝごとに改ページする</label>
                                <%End If%>
							</td>
                            <%If cfGetDeviceTypeWithoutOS <> G_CON_DEVICE_SMARTPHONE Then%>
							    <td class="cell_field" style="vertical-align:middle; border-left:none;">
                	                <input type="radio" name="rdoPageBreak" id="rdoPageBreak_<%=P_CON_PAGE_BREAK_OFF %>"    value="<%=P_CON_PAGE_BREAK_OFF%>" checked ><label for="rdoPageBreak_<%=P_CON_PAGE_BREAK_OFF%>"  >配送パターンごとに改ページしない</label> <br />
	                                <input type="radio" name="rdoPageBreak" id="rdoPageBreak_<%=P_CON_PAGE_BREAK_ON %>"     value="<%=P_CON_PAGE_BREAK_ON%>"          ><label for="rdoPageBreak_<%=P_CON_PAGE_BREAK_ON%>"  >配送パターンごとに改ページする</label>
							    </td>
                            <%End If%>
						</tr>
						<tr>
							<td class="cell_header" rowspan=4 <%=xNowrap%>>日付指定</td>
							<td class="cell_field" colspan=3>
								<input type="radio" value="1" name="rdoHidukeSitei" id="rdoHidukeSitei_1" checked>
									<label for="rdoHidukeSitei_1"><% = apstrLabelJuchubi %></label>
								<input type="radio" value="2" name="rdoHidukeSitei" id="rdoHidukeSitei_2">
									<label for="rdoHidukeSitei_2"><% = apstrLabelNohinbi %></label>
                                <%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE Then%>
                                    <br />
                                <%End If%>
							    <input type="radio" value="3" name="rdoHidukeSitei" id="rdoHidukeSitei_3">
								    <label for="rdoHidukeSitei_3">ﾋﾟｯｷﾝｸﾞ日</label>
							</td>
						</tr>
						<tr>
							<td class="cell_field" colspan=3>
								<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>
									<input type="checkbox" id="chkDenpyo" class="chk_vis" checked>
								<%Else%>
									<input type="checkbox" id="chkDenpyo" checked>
								<%End If%>
								<label for="chkDenpyo">修正・追加伝票を含む</label>
							</td>
						</tr>
						<tr>
							<td class="cell_field" colspan=3>
								<%Call csDateKikanHtml(1)%>
							</td>
						</tr>
						<tr>
							<td class="cell_field" colspan=3>
								<%Call csDateFromHtml_Positioning(435,200)
								Select Case cfGetDeviceTypeWithoutOS
								Case G_CON_DEVICE_SMARTPHONE%>
									<br />
								<%End Select%>
								<%Call csDateToHtml_Positioning(435,455)%>
							</td>
						</tr>
						<tr>
							<td class="cell_header" <%=xNowrap%>>改ページ条件</td>
							<td class="cell_field">
								<input type="radio" value="1" name="rdoKaiPage" id="rdoKaiPage_1" checked>
									<label for="rdoKaiPage_1">なし(プレビュー時のみ有効)</label>
									<%If cfGetDeviceTypeWithoutOS = G_CON_DEVICE_SMARTPHONE Then%>		
										<br />		
									<%End If%>		
								<input type="radio" value="2" name="rdoKaiPage" id="rdoKaiPage_2">
									<label for="rdoKaiPage_2">店舗単位</label>
							</td>
<%						Select Case cfGetDeviceTypeWithoutOS%>
<%						Case G_CON_DEVICE_SMARTPHONE%>
							</tr>
							<tr>
<%						End Select%>
							<td class="cell_header" <%=xNowrap%>>出力条件</td>
							<td class="cell_field">
								<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>
									<input type="checkbox" id="chkShuturyokuJouken" class="chk_vis"/>
								<%Else%>
									<input type="checkbox" id="chkShuturyokuJouken"/>
								<%End If%>	
								<label for="chkShuturyokuJouken">科目単位での出力有</label>
							</td>
						</tr>
<%					Select Case cfGetDeviceTypeWithoutOS%>
<%						Case G_CON_DEVICE_PC,G_CON_DEVICE_TABLET%>
						<tr>
							<td class="cell_header">受注内容出力単位</td>
							<td class="cell_field" colspan=3>
								<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
									<tr>
										<td>
											<input type="radio" value="1" name="rdoJuchuShuturyokuTanni" id="rdoJuchuShuturyokuTanni_1" checked>
												<label for="rdoJuchuShuturyokuTanni_1">伝票単位</label>
										</td>
										<td>
											<div id="divHattyuCommentCheckbox" style="display:<%=apintHattyuCommentDisp%>;">
												&nbsp;(
												<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>
													<input type="checkbox" name="chkHattyuCommentDisp" id="HattyuCommentCheckbox" class="chk_vis"/>
												<%Else%>
													<input type="checkbox" name="chkHattyuCommentDisp" id="HattyuCommentCheckbox"/>
												<%End If%>	
												<label for="HattyuCommentCheckbox">
													発注コメント表示)
												</label>
											</div>	
										</td>
										<td>
											&nbsp;<input type="radio" value="2" name="rdoJuchuShuturyokuTanni" id="rdoJuchuShuturyokuTanni_2">
												<label for="rdoJuchuShuturyokuTanni_2">食材単位(店舗別)</label>
										</td>
										</tr>
								</table>
							</td>
						</tr>
<%						Case G_CON_DEVICE_SMARTPHONE%>
	<%						if apintHattyuCommentUseFlg = 0 then%>
							<tr>
								<td class="cell_header" nowrap>受注内容出力単位</td>
								<td class="cell_field" colspan=3>
									<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
										<tr>
											<td>
												<input type="radio" value="1" name="rdoJuchuShuturyokuTanni" id="rdoJuchuShuturyokuTanni_1" checked>
													<label for="rdoJuchuShuturyokuTanni_1">伝票単位</label>
											</td>
											<td>
												&nbsp;<input type="radio" value="2" name="rdoJuchuShuturyokuTanni" id="rdoJuchuShuturyokuTanni_2">
													<label for="rdoJuchuShuturyokuTanni_2">食材単位(店舗別)</label>
											</td>
											</tr>
									</table>
								</td>
							</tr>
	<%						else%>
							<tr>
								<td class="cell_header" rowspan="2" nowrap>受注内容出力単位</td>
								<td class="cell_field" colspan=3>
									<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
										<tr>
											<td>
												<input type="radio" value="1" name="rdoJuchuShuturyokuTanni" id="rdoJuchuShuturyokuTanni_1" checked>
													<label for="rdoJuchuShuturyokuTanni_1">伝票単位</label>
											</td>
											<td>
												<div id="divHattyuCommentCheckbox" style="display:<%=apintHattyuCommentDisp%>;">
													&nbsp;&nbsp;&#040;
													<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>
														<input type="checkbox" name="chkHattyuCommentDisp" id="HattyuCommentCheckbox" class="chk_vis"/>
													<%Else%>
														<input type="checkbox" name="chkHattyuCommentDisp" id="HattyuCommentCheckbox"/>
													<%End If%>
													<label for="HattyuCommentCheckbox">
														発注ｺﾒﾝﾄ表示&#041;
													</label>
												</div>	
											</td>
										</tr>
									</table>
								</td>
							</tr>
							<tr>
								<td class="cell_field" colspan=3>
									&nbsp;<input type="radio" value="2" name="rdoJuchuShuturyokuTanni" id="rdoJuchuShuturyokuTanni_2">
										<label for="rdoJuchuShuturyokuTanni_2">食材単位(店舗別)</label>
								</td>
							</tr>
<%							end if%>
<%						End Select%>
						<tr>
							<td class="cell_header" <%=xNowrap%>">食材表示単位</td>
							<td class="cell_field" colspan=3>
								<input type="radio" value="1" name="rdoShokuzaiTanni" id="rdoShokuzaiTanni_1" checked>
									<label for="rdoShokuzaiTanni_1">単価単位</label>
								<input type="radio" value="2" name="rdoShokuzaiTanni" id="rdoShokuzaiTanni_2">
									<label for="rdoShokuzaiTanni_2">発注単位</label>
							</td>
						</tr>
<%						Select Case cfGetDeviceTypeWithoutOS%>
<%						Case G_CON_DEVICE_PC%>
					    <!--発注区分対象(発注区分対象フラグがONの時のみ表示)-->
					    <%If apintHacchuKbnFlg = 1 Then %>
					    <tr>
					        <td class="cell_header" nowrap>
					            発注区分対象
					        </td>
					        <td class="cell_field" colspan="3" nowrap>
					            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>"  value="<%=P_CON_HATTYU_KBN_ALL %>" checked><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>" >全て</label>
					            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"   value="<%=P_CON_HATTYU_KBN_NORMAL %>"         ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"  >通常発注分</label>
					            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>"  value="<%=P_CON_HATTYU_KBN_ADD %>"        ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>" >通常締後の追加発注分のみ</label>
					        </td>
					    </tr>
					    <%End If %>
     					<!--トーホー様企業と取引のある仕入先が存在フラグがONの時のみ表示)-->
					    <%If apExistTohoTradeKigyoFlg Then %>
					    <tr>
					        <td class="cell_header" nowrap>
					            伝票種別
					        </td>
					        <td class="cell_field" colspan="3" nowrap>
					            <input type="radio" name="rdoDenpyoShubetu" id="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_ALL %>"  value="<%=P_CON_DENPYO_SHUBETU_ALL %>" checked><label for="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_ALL %>" >全て</label>
					            <input type="radio" name="rdoDenpyoShubetu" id="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_NORMAL %>"   value="<%=P_CON_DENPYO_SHUBETU_NORMAL %>"         ><label for="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_NORMAL %>"  >通常</label>
					            <input type="radio" name="rdoDenpyoShubetu" id="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_CHOKUSOU %>"  value="<%=P_CON_DENPYO_SHUBETU_CHOKUSOU %>"        ><label for="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_CHOKUSOU %>" >お客様直送</label>
					        </td>
					    </tr>
					    <%End If %>
					</tbody>
				</table>
			</td>
		</tr>
		<tr>
			<td>
				<table align="right">
						<tr>
							<td>
								<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" class="img_button img_right" id="imgReset">
							</td>
						</tr>
<%						Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
						<!--タブレット,スマートフォンの場合-->
					    <!--発注区分対象(発注区分対象フラグがONの時のみ表示)-->
					    <%If apintHacchuKbnFlg = 1 Then %>
					    <tr>
					        <td class="cell_header" nowrap>
					            発注区分対象
					        </td>
					        <td class="cell_field" colspan="3" >
					            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>"  value="<%=P_CON_HATTYU_KBN_ALL %>" checked><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ALL %>" >全て</label>
					            <% = cfIIf(cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE,"<br/>","") %>
					            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"   value="<%=P_CON_HATTYU_KBN_NORMAL %>"         ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_NORMAL %>"  >通常発注分</label>
					            <% = cfIIf(cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE,"<br/>","") %>
					            <input type="radio" name="rdoHacchuKbnTaisho" id="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>"  value="<%=P_CON_HATTYU_KBN_ADD %>"        ><label for="rdoHacchuKbnTaisho_<%=P_CON_HATTYU_KBN_ADD %>" >通常締後の<% = cfIIf(cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE,"<br/><span style='padding-left:28px'>","<span>") %>追加発注分のみ</span></label>
					        </td>
					    </tr>
					    <%End If %>
     					<!--トーホー様企業と取引のある仕入先が存在フラグがONの時のみ表示)-->
					    <%If apExistTohoTradeKigyoFlg Then %>
					    <tr>
					        <td class="cell_header" nowrap>
					            伝票種別
					        </td>
					        <td class="cell_field" colspan="3" nowrap>
					            <input type="radio" name="rdoDenpyoShubetu" id="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_ALL %>"  value="<%=P_CON_DENPYO_SHUBETU_ALL %>" checked><label for="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_ALL %>" >全て</label>
					            <% = cfIIf(cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE,"<br/>","") %>
					            <input type="radio" name="rdoDenpyoShubetu" id="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_NORMAL %>"   value="<%=P_CON_DENPYO_SHUBETU_NORMAL %>"         ><label for="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_NORMAL %>"  >通常</label>
					            <% = cfIIf(cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE,"<br/>","") %>
					            <input type="radio" name="rdoDenpyoShubetu" id="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_CHOKUSOU %>"  value="<%=P_CON_DENPYO_SHUBETU_CHOKUSOU %>"        ><label for="rdoDenpyoShubetu_<%=P_CON_DENPYO_SHUBETU_CHOKUSOU %>" >お客様直送</label>
					        </td>
					    </tr>
					    <%End If %>
						<tr class="cell_searchtitle">
							<td width="100%" colspan="5" align="right" style="padding:5px 5px 5px 5px;">
								<table>
								<tr>
									<td colspan=2>
										<table width="130px" class="tblResetBtn" align="right">
										<tr>
											<td><img src="<%= G_CON_IMG_ICON_MARK_RESET %>"></td>
											<td>入力リセット</td>
										</tr>
										</table>
									</td>
<%							Select Case cfGetDeviceType'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then」に書き換えること・書き換え後このコメントも消すこと%>
<%							Case G_CON_DEVICE_IPHONE%>
							<!--iPhoneの場合-->
								</tr>
								<tr>
<%							End Select%>
									<td>
										<table width="120px" class="tblSearchBtn">
										<tr>
											<td><img src="<%= G_CON_IMG_ICON_MARK_SEARCH %>" style="width:auto;height:auto;"></td>
											<td>検索実行</td>
										</tr>
										</table>
									</td>
								<%If cfGetDeviceType <> G_CON_DEVICE_ANDROID_PHONE Then'2015/07/15コメント:cfGetDeviceTypeは使用禁止なので、改修時に「If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then」に書き換えること・書き換え後このコメントも消すこと%>
									<td>
										<table width="130px" class="tblPreviewBtn" id="tblPreviewBtn">
										<tr>
											<td><img src="<%= G_CON_IMG_ICON_PDF %>"></td>
											<td>プレビュー</td>
										</tr>
										</table>
									</td>
								<%End If%>
								</tr>
								</table>
							</td>
						</tr>
					</tbody>
<%						End Select%>
				</table>
			</td>
		</tr>
	</table>
</div>

	<!-- ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_Mode"          name="Select_Common_Mode"          value="1">
	<input type="hidden" id="idSelect_Common_LogonShiireCd" name="Select_Common_LogonShiireCd" value="<%= Session("WK_ComCD")%>">
	<input type="hidden" id="idSelect_Common_LogonEigyoCd"  name="Select_Common_LogonEigyoCd"  value="<%= Session("wk_BrcCD")%>">
	<input type="hidden" id="idSelect_Common_FormId"        name="Select_Common_FormId"        value="idFrmKensaku">
	<!-- ﾊﾟﾗﾒｰﾀ化ｸｴﾘ対応ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"     name="Select_Common_LogonShiiresakiCd"	value="<%= Session("WK_ComCD") %>">
	<input type="hidden" id="idSelect_Common_MstReferType"          name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_FlagMaintenanceOnly"	name="Common_FlagMaintenanceOnly"		value="<%= cfIIf(apblnFlagMaintenanceOnly, 1, 0) %>">

	<!-- ダウンロード押下時用 -->
	<input type="hidden" id="hidPhase"       name="Phase"       value="">
	<input type="hidden" id="hidDate"        name="Date"        value="">
	<input type="hidden" id="hidKigyouCD"    name="KigyouCD"    value="">
	<input type="hidden" id="hidHaisoCD"     name="HaisoCD"     value="">
	<input type="hidden" id="hidPickingBi"   name="PickingBi"   value="">
	<input type="hidden" id="hidSelectedKey" name="SelectedKey" value="">

	<!-- 検索条件保持(明細用) -->
	<input type="hidden" id="hidEigyoshoSelector"        name="EigyoshoSelector"        value=""><%'選択営業所CD%>
	<input type="hidden" id="hidSKigyoSelector"          name="hidSKigyoSelector"          value=""><%'企業CD%>
	<input type="hidden" id="hidSKamokuSelector"         name="hidSKamokuSelector"         value=""><%'科目CD%>
	<input type="hidden" id="hidSHaisoPatternSelector"   name="hidSHaisoPatternSelector"   value=""><%'配送パターンCD%>
	<input type="hidden" id="hidHaisoSyuyakuChkFlg"      name="hidHaisoSyuyakuChkFlg"      value=""><%'配送集約ﾌﾗｸﾞ%>
	<input type="hidden" id="hidrdoHidukeSitei"          name="hidrdoHidukeSitei"          value=""><%'日付指定[受注日/納品日]%>
	<input type="hidden" id="hidchkDenpyo"               name="hidchkDenpyo"               value=""><%'修正・追加伝票を含む%>
	<input type="hidden" id="hidrdoDateKikan"            name="hidrdoDateKikan"            value=""><%'日付指定[単日指定/範囲指定]%>
	<input type="hidden" id="hidDateFrom"                name="hidDateFrom"                value=""><%'日付FROM%>
	<input type="hidden" id="hidDateTo"                  name="hidDateTo"                  value=""><%'日付TO%>
	<input type="hidden" id="hidrdoKaiPage"              name="hidrdoKaiPage"              value=""><%'改ページ[なし/店舗単位]%>
	<input type="hidden" id="hidchkShuturyokuJouken"     name="hidchkShuturyokuJouken"     value=""><%'科目単位での出力有%>
	<input type="hidden" id="hidrdoJuchuShuturyokuTanni" name="hidrdoJuchuShuturyokuTanni" value=""><%'受注内容出力単位%>
	<input type="hidden" id="hidrdoShokuzaiTanni"        name="hidrdoShokuzaiTanni"        value=""><%'食材表示単位%>
	<input type="hidden" id="hidHattyuCommentUseFlg"     name="hidHattyuCommentUseFlg"	   value="<%=apintHattyuCommentUseFlg%>"><%'発注コメント使用フラグ[0:不可/1:可]%>
	<input type="hidden" id="hidHacchuKbnFlg"            name="hidHacchuKbnFlg"            value="<%=apintHacchuKbnFlg%>"><%'発注区分対象 使用フラグ[0:不可/1:可]%>
	<input type="hidden" id="hidHattyuCommentChkFlg"     name="hidHattyuCommentChkFlg"	   value=""><%'発注コメント表示チェックフラグ[false:表示なし/true:表示あり]%>
	<input type="hidden" id="hidHacchuKbn"               name="hidHacchuKbn"            value="">      <%'発注区分対象%>
	<input type="hidden" id="hidDenpyoShubetu"           name="hidDenpyoShubetu"           value="">   <%'伝票種別%>
	<input type="hidden" id="hidExistTohoTradeKigyoFlg"  name="hidExistTohoTradeKigyoFlg"  value="<%=apExistTohoTradeKigyoFlg%>"><%'トーホー様企業と取引のある仕入先が存在フラグ[0:存在しない/1:存在する]%>
	
	<!-- 明細条件保持 -->
	<input type="hidden" id="hidJuchuNaiyouFlag"     value=""><%'受注内容ボタン表示・非表示フラグ[1:表示/0:非表示]%>
	<input type="hidden" id="hidapstrSysDate"        value=""><%'ワーク作成日時[WJ_受注照会]%>
	<input type="hidden" id="hidPdfSysDate"          value=""><%'ワーク作成日時[SVJ_受注照会]%>
	<input type="hidden" id="hidCheckKigyoCd"        value=""><%'明細部で選択した企業CD(カンマ編集)%>
	<input type="hidden" id="hidCheckDate"           value=""><%'明細部で選択した日付(カンマ編集)%>
	<input type="hidden" id="hidCheckSelectedKey"    value=""><%'明細部で選択したキー項目(カンマ編集)%>
	<input type="hidden" id="hidKigyoCheckKigyoCd"   value=""><%'明細部(企業明細)で選択した企業CD(カンマ編集)%>
	<input type="hidden" id="hidKigyoCheckDate"      value=""><%'明細部(企業明細)で選択した日付(カンマ編集)%>
	<input type="hidden" id="hidModoruPhase"         value=""><%'戻るときのPHASE設定[true:企業画面に戻る / false:店舗画面に戻る]%>
	<input type="hidden" id="hidDisplayMode"         value=""><%'画面表示モード[0:企業明細/1:店舗明細/2:受注内容明細]%>
	
	<input type="hidden" id="hidCheckHaisoCd"        value=""><%'明細部で選択した配送パターンCD(カンマ編集)%>
	<input type="hidden" id="hidKigyoCheckHaisoCd"   value=""><%'明細部(企業明細)で選択した配送パターンCD(カンマ編集)%>
	<input type="hidden" id="hidCheckPickingBi"      value=""><%'明細部で選択したﾋﾟｯｷﾝｸﾞ日(カンマ編集)%>
	<input type="hidden" id="hidKigyoCheckPickingBi" value=""><%'明細部(企業明細)で選択したﾋﾟｯｷﾝｸﾞ日(カンマ編集)%>
	

</form>
<%
End Sub
%>
<%
Function afGetHattyuCommentUseFlg()
'************************************************************************
'*	関数名		: Function afGetHattyuCommentUseFlg()
'*	機能概要	: 発注コメント使用有無取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.9.19 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetHattyuCommentUseFlg = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 発注時ｺﾒﾝﾄ使用区分 "
	xSql = xSql & "  FROM M_取引設定 "
	xSql = xSql & " WHERE 仕入先CD=" &  CLng(Trim(CStr(Session("wk_ComCD"))))
	xSql = xSql & " AND 発注時ｺﾒﾝﾄ使用区分 = 1"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, true)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintHattyuCommentUseFlg = 0
			apintHattyuCommentDisp = "none"
		Case SQL_SUCCESS
			apintHattyuCommentUseFlg = 1
			apintHattyuCommentDisp = "block"
	End Select
	'正常終了
	afGetHattyuCommentUseFlg = True
	
End Function
%>



<%
Function afGetHacchuKbnTaishoUseFlg()
'************************************************************************
'*	関数名		: Function afGetHacchuKbnTaishoUseFlg()
'*	機能概要	: 発注区分対象使用可否チェック
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*  更新履歴    : Rev 14.12.4  新規作成 by 藤本
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetHacchuKbnTaishoUseFlg = False
	
	'M_取引設定

	xSql = ""
	xSql = xSql & " SELECT TOP 1 M_取引設定.企業CD "
	xSql = xSql & " FROM M_取引設定 "
    xSql = xSql & " INNER JOIN M_配送基本2014_追加 "
    xSql = xSql & "     ON M_取引設定.企業CD = M_配送基本2014_追加.企業CD "
    xSql = xSql & "    AND M_取引設定.仕入先CD = M_配送基本2014_追加.仕入先CD "
	xSql = xSql & " WHERE M_取引設定.仕入先CD = " &  CLng(Trim(CStr(Session("wk_ComCD"))))
	xSql = xSql & "   AND M_取引設定.追加配送区分 = 1 "

	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, true)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetHacchuKbnTaishoUseFlg(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
	    '発注区分対象 非表示
		apintHacchuKbnFlg = 0
	Case Else
		'SQL_SUCCESS
	    '発注区分対象 表示
		apintHacchuKbnFlg = 1
	End Select
	
	'正常終了
	afGetHacchuKbnTaishoUseFlg = True
	
End Function

Function selectExistAllEigyoshoControlFlg()
    '************************************************************************
    '*  関数名      : Function afselectExistAll()
    '*  機能概要    : ログイン営業所CD = 0 かつ M_仕入先.営業所無しユーザ全営業所操作フラグ = True であるかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        : TJR240からコピー
	'*  更新履歴    : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
    '************************************************************************
	Dim xSql
	Dim xParameterList
    Dim rListTbl()
    Dim rListCnt
    selectExistAllEigyoshoControlFlg = False
	Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_仕入先].[営業所無しユーザ全営業所操作フラグ]"
	xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)			'仕入先CD:Numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "selectExistAllEigyoshoControlFlg(common.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_SUCCESS
		'SQL_SUCCESS
        If Session("wk_BrcCD") = 0 Then
	        apEigyoshoResultFlg = rListTbl(0, 0)
        End If
		selectExistAllEigyoshoControlFlg = True
	Case Else
	End Select
	Set xParameterList = Nothing

End Function

Function selectExistTohoOrderingGroupUseFlg()
    '************************************************************************
    '*  関数名      : Function selectExistTohoOrderingGroupUseFlg()
    '*  機能概要    : M_企業仕入先.ﾄｰﾎｰ発注グループ利用フラグ = 1 の企業仕入先が存在するかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        :
	'*  更新履歴    : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 白水
   '************************************************************************
	Dim xSql
	Dim xParameterList
    selectExistTohoOrderingGroupUseFlg = False
    Set xParameterList = New ParameterList
	
	xSql = "SELECT"
	xSql = xSql & " [M_企業仕入先].[企業CD]"
	xSql = xSql & " FROM [M_企業仕入先] WITH(NOLOCK)" 
	xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)			'仕入先CD:Numeric(8, 0)
    xSql = xSql & " AND [M_企業仕入先].[ﾄｰﾎｰ発注グループ利用フラグ] = 1"

    Select Case cfIsExistData_CPT(xSql, xParameterList, "selectExistTohoOrderingGroupUseFlg(meisai_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode) 
	Case SQL_NG
	    selectExistTohoOrderingGroupUseFlg = False
    Case SQL_DATA_NONE
        selectExistTohoOrderingGroupUseFlg = True
    Case Else
		'SQL_SUCCESS
		apExistTohoOrderingGroupUseFlg = True
        selectExistTohoOrderingGroupUseFlg = True
	End Select
	Set xParameterList = Nothing

End Function

Function selectExistTohoTradeKigyoFlg()
    '************************************************************************
    '*  関数名      : Function selectExistTohoTradeKigyoFlg()
    '*  機能概要    : トーホー様企業と取引のある仕入先が存在するかどうか判定
    '*  引数        : なし
	'*  戻り値      : True/False
    '*  備考        :
	'*  更新履歴    : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263）新規作成 by 白水
   '************************************************************************
	Dim xSql
	Dim xParameterList
    selectExistTohoTradeKigyoFlg = False
    Set xParameterList = New ParameterList
	
    xSql = "SELECT TOP 1 * FROM [M_店舗仕入先選択] WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_企業仕入先] WITH(NOLOCK)"
	xSql = xSql & "  ON [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD]" 
	xSql = xSql & " AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
	xSql = xSql & " WHERE EXISTS ("
	xSql = xSql & "     SELECT * FROM [M_FTP企業管理_新] WITH(NOLOCK)"
	xSql = xSql & "     WHERE [M_FTP企業管理_新].[企業CD] = [M_店舗仕入先選択].[企業CD]"
	xSql = xSql & " )"
	xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = ? "
	xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] > 0"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)			'仕入先CD:Numeric(8, 0)
	
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "selectExistTohoTradeKigyoFlg(meisai_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode) 
	Case SQL_NG
	    selectExistTohoTradeKigyoFlg = False
    Case SQL_DATA_NONE
        selectExistTohoTradeKigyoFlg = True
    Case Else
		'SQL_SUCCESS
		apExistTohoTradeKigyoFlg = True
        selectExistTohoTradeKigyoFlg = True
	End Select
	Set xParameterList = Nothing

End Function
%>
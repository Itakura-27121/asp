<!-- KigyoShokuzai_tmf420_Search.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoShokuzai_tmf420_Search.asp
'*  機能概要        : 食材情報検索レイヤー共通処理
'*  備考            : 
'*  更新履歴        : Rev 15.1.28   新規作成 by 内田
'************************************************************************

Const P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK = 10000    '空きコード検索での範囲件数(空きコードのみ)
Const P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_WITH_REGIST = 1000    '空きコード検索での範囲件数(登録済みも表示)

Sub csCreateKigyoShokuzai_tmf420_SearchLayerHtml_Param(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateKigyoShokuzai_tmf420_SearchLayerHtml_Param
'*  機能概要    : 食材情報検索画面のHTMLを作成
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
Dim xWidth
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        xWidth = "1000px"
    Else
        xWidth = "930px"
    End If
Dim xNumberOnlyBlankText
    xNumberOnlyBlankText = FormatNumber(P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK, 0, -1, 0, -1)
%>
<div id="idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>" class="PopupWrapper<% = xSecond %> common_search_background" style="width:<%=xWidth%>; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left" style="text-align:left;">登録状況を確認する
		    <br /><span style="font-size:11pt; font-weight:normal;">未登録の食材コードを探す機能です。</span>
		    <img src="<% = G_CON_IMG_BTN_HELP %>" class="img_button" alt="ヘルプ" title="ヘルプ"
		        onclick="csOpenHelpPdfKigyoShokuzai_tmf420_Search<% = xSecond %>();">
		</div>
		
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmKigyoShokuzai_tmf420_Search<% = xSecond %>" class="clearfix">
			<table style="width:100%; float:left;">
			    <tr>
				    <td class="common_search_cell_header cell_center">
				        <table style="width:100%;">
			            <colgroup>
				            <col width="10%"/>
				            <col width="80%"/>
				            <col width="10%"/>
			            </colgroup>
				            <tr>
				                <td>&nbsp;</td>
				                <td style="border-style:none;" class="common_search_cell_header cell_center">検索条件</td>
				                <td>
				                    <img src="<%= G_CON_IMG_BTN_MAXIMIZE_BLACK %>" id="idImgKigyoShokuzai_tmf420_SearchMiniMaxize<% = xSecond %>" 
				                     class="img_button img_right" alt="検索条件の表示切替" title="検索条件の表示切替" 
				                     onclick="csChangeKensakuDisplay_KigyoShokuzai_tmf420_Search<% = xSecond %>();">
				                </td>
				            </tr>
				         </table>
				    </td>
			    </tr>
			</table>
			<div id="divKigyoShokuzai_tmf420_SearchKensakuDisplay<% = xSecond %>">
			    <table style="width:100%; float:left;">
			    <colgroup>
				    <col width="110px"/>
				    <col width="440px"/>
				    <col width="110px"/>
				    <col width="*"/>
			    </colgroup>
	                <!-- 表示件数 -->	    
			        <tr>
				        <td class="common_search_cell_header">
					        表示件数
				        </td>
				        <td colspan="3" class="common_search_cell_field">
					        <select id="idKigyoShokuzai_tmf420_Search<% = xSecond %>_selDispMaxCnt" class="selNum3">
						        <option value="5">5</option>
						        <option value="10" selected>10</option>
						        <option value="15">15</option>
						        <option value="20">20</option>
						        <option value="25">25</option>
						        <option value="50">50</option>
						        <option value="100">100</option>
					        </select>件
				        </td>
			        </tr>
	                <!-- 検索方法 -->	    
			        <tr id="idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_trDataType">
				        <td class="common_search_cell_header">
					        検索方法
				        </td>
				        <td colspan="3" class="common_search_cell_field">
					        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE%>">
					            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method"
					                 id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE%>"
					                 value="<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE%>" checked/>
					            企業食材コード検索
					        </label>
					        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE%>">
					            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method"
						             id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE%>"
						             value="<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE%>"/>
					            最終コード検索
					        </label>
					        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>">
					            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method"
						             id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>"
						             value="<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>"/>
					            空きコード検索
					        </label>
						    （
                            <label for="chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi">
                                <input type="checkbox" id="chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi" disabled>
                                登録済み食材コードも表示する
					        </label>
					         ）
					        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME%>">
					            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method"
						             id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME%>"
						             value="<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME%>"/>
					            企業食材名称検索
					        </label>
				        </td>
			        </tr>
	                <!-- 食材ｺｰﾄﾞ指定方法 -->	    
	                <tr>
				        <td rowspan="3" class="common_search_cell_header">
					        企業食材コード
				        </td>
				        <td colspan="3" class="common_search_cell_field">
			                <table style="width:100%;">
			                <colgroup>
				                <col width="130px"/>
				                <col width="150px"/>
				                <col width="*"/>
			                </colgroup>
			                <tr>
		                        <td class="common_search_cell_field" style="border-style:none;"  nowrap>
    		                        <input type="text" class="txt_left" id="idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From" value="" style="ime-mode:disabled;" maxlength="13"
    		                         onblur="csOnBlurCodeToKigyoShokuzai_tmf420_Search<% = xSecond %>();">
    		                        <textarea id="idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode" style="width: 125px; height: 45px; ime-mode:disabled; display:none;"></textarea>
			                        <input type="hidden" id="hidKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeMulti" value="">
	                            </td>
	                            <td class="common_search_cell_field" style="vertical-align: top; border-style:none; padding-top:3px;" nowrap>
	    	                        <span style="vertical-align: top;">
	    		                        &nbsp;～&nbsp;
	    		                        <input type="text" class="txt_left txtDisabled " id="idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To" value="" style="ime-mode:disabled;" maxlength="13" disabled>
	    	                        </span>
	                            </td>
	                            <td class="common_search_cell_field" style ="vertical-align: top; border-style:none; padding-top:3px;" nowrap>
                                    <label for="chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed" style="margin-right:5px;">
                                        <input type="checkbox" id="chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed" onclick="csOnclickNumberFixedKigyoShokuzai_tmf420_Search<% = xSecond %>();" >
                                        企業食材コード（To）を指定しない（<%= xNumberOnlyBlankText %>件固定検索）
				                    </label>
				                    <input type="button" id="btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber" value="次の<%= xNumberOnlyBlankText %>件" onclick="csOnBlurCodeToKigyoShokuzai_tmf420_Search<% = xSecond %>(true);" />
	                            </td>
		                    </tr>
		                    </table>
		                </td>
	                </tr>
	                <!-- 食材コード -->	    
			        <tr>
				        <td colspan="3" class="common_search_cell_field">
	                        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_VALUE%>">
	                            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei" id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_VALUE%>" value="<%=G_CON_SHITEI_METHOD_VALUE%>" checked>
	                            値指定
	                        </label>
	                        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
	                            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei" id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_MULTIPLE%>" value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
	                            複数指定
	                        </label>
	                        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
	                            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei" id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>" value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
		                        前方一致
		                    </label>
	                        <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_RANGE%>">
	                            <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei" id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_RANGE%>" value="<%=G_CON_SHITEI_METHOD_RANGE%>">
	                            範囲指定
	                        </label>
                        </td>
	                </tr>
	                <!-- 食材コードの型選択 -->	    
			        <tr>
				        <td colspan="3" class="common_search_cell_field">
			                <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER%>">
				                <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType" id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER%>" value="<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER%>" checked>
    			                食材コードを数値として扱う
    			            </label>
			                <label for="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING%>">
				                <input type="radio" name="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType" id="rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING%>" value="<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING%>">
    			                食材コードを文字列として扱う
    			            </label>
				        </td>
			        </tr>
	                <!-- 企業食材名称 -->	    
			        <tr>
				        <td class="common_search_cell_header">
					        企業食材名称
				        </td>
				        <td class="common_search_cell_field">
					        ＊<input type="text" class="txt_left txtDisabled " id="idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtName" maxlength="50" style="width:330px;" disabled>＊
				        </td>
				        <td class="common_search_cell_header">
					        規格
				        </td>
				        <td class="common_search_cell_field">
					        ＊<input type="text" class="txt_left txtDisabled " id="idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKikaku" maxlength="20" style="width:160px;" disabled>＊
				        </td>
			        </tr>
			    </table>
	        </div>
		</form>
        <%'コマンドボタン部%>
        <br />
        <table align="right" width="25%">
        <tr>
	        <td width="50%" align="center">
		        <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnClear" alt="クリア" title="クリア" />
	        </td>
	        <td width="50%" align="center">
		        <img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnSearch" alt="検索" title="検索" />
	        </td>
        </tr>
        </table>
	</div>
	
	<%'明細部%>
	<div id="idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
</div>
<%
End Sub
%>

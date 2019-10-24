<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="2">
			対象設定選択
		</td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiHacchuKigyoSearchAreaOpener_TN">
			<span class="LayerTitle">企業名</span>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="selKigyo" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<table width="100%">
			<tr>
				<td width="160px">
					<input type="text" id="selKigyo_Text" maxlength="20" class="txtAlphabet txt_100per" />
				</td>
				<td>
					<select id="selKigyo" style="display:inline;">
					</select>
					<input type="hidden" id="selKigyo_InitValue"       value="<% = aplngKigyoCd %>">
					<input type="hidden" id="selKigyo_FlagNoSelect"    value="1">
					<input type="hidden" id="selKigyo_RequireEigyosho" value="0">
					<div id="idChangeKigyoJSON" class="nodisp"></div>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
	<colgroup>
		<col width="100px">
		<col width="260px">
		<col width="*">
		<col width="260px">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="4">
			食材検索条件
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先コード
		</td>
		<td class="cell_field" colspan="3">
			<div id="idShiiresakiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="txtShiiresakiCodeFrom" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShiiresakiCodeFrom %>" />
			</div>
			<div id="idShiiresakiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="txtShiiresakiCode" class="txtCode"><% = apstrShiiresakiCode %></textarea>
				<input type="hidden" id="txtShiiresakiCodeTemp" />
			</div>
			<div id="idShiiresakiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="txtShiiresakiCodeTo" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShiiresakiCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=P_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="rdoShiiresakiCodeShiteiMethod"
					 id="rdoShiiresakiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=P_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintShiiresakiCodeMethod, P_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			仕入先名
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="txtShiiresakiName" class="txtName" maxlength="50"
			 value="<% = apstrShiiresakiName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'LastUpdateDate')">
				最終更新日
			</span>
		</td>
		<td class="cell_field" colspan="3">
			<input type="text" id="txtLastUpdateDate_Y" class="txtNum4" maxlength="4" value="<% = Replace(cfYear(apstrLastUpdateDate), "9999", "") %>"
			 style="vertical-align:middle;" />年
			<select id="selLastUpdateDate_M">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrLastUpdateDate), "99") %>
			</select>月
			<select id="selLastUpdateDate_D">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apstrLastUpdateDate), "99") %>
			</select>日
			<span id="idLastUpdateDate_Weekday">　</span>
			<img name="imgLastUpdateDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　以降
			<img name="imgShiteiNashi" src="<% = G_CON_IMG_BTN_SHITEINASHI %>" class="img_button" style="vertical-align: middle; margin-left: 20px;"
			 alt="指定無し" title="指定無し" />
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			取扱食材
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoToriatsukaiKubun_<%=P_CON_TORIATSUKAI_KUBUN_ALL%>">
				<input type="radio" name="rdoToriatsukaiKubun"
				 id="rdoToriatsukaiKubun_<%=P_CON_TORIATSUKAI_KUBUN_ALL%>"
				 value="<%=P_CON_TORIATSUKAI_KUBUN_ALL%>"
				 <% = cfCompareToChecked(apintToriatsukaiKubun, P_CON_TORIATSUKAI_KUBUN_ALL) %>
				 />全て
			</label>
			<label for="rdoToriatsukaiKubun_<%=P_CON_TORIATSUKAI_KUBUN_CURRENT%>">
				<input type="radio" name="rdoToriatsukaiKubun"
				 id="rdoToriatsukaiKubun_<%=P_CON_TORIATSUKAI_KUBUN_CURRENT%>"
				 value="<%=P_CON_TORIATSUKAI_KUBUN_CURRENT%>"
				 <% = cfCompareToChecked(apintToriatsukaiKubun, P_CON_TORIATSUKAI_KUBUN_CURRENT) %>
				 />取扱中
			</label>
			<label for="rdoToriatsukaiKubun_<%=P_CON_TORIATSUKAI_KUBUN_DISCON%>">
				<input type="radio" name="rdoToriatsukaiKubun"
				 id="rdoToriatsukaiKubun_<%=P_CON_TORIATSUKAI_KUBUN_DISCON%>"
				 value="<%=P_CON_TORIATSUKAI_KUBUN_DISCON%>"
				 <% = cfCompareToChecked(apintToriatsukaiKubun, P_CON_TORIATSUKAI_KUBUN_DISCON) %>
				 />取扱終了
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材コード
		</td>
		<td class="cell_field" colspan="3">
			<div id="idShokuzaiCodeText" class="left wrapTxtCodeFrom">
				<input type="text" id="txtShokuzaiCodeFrom" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShokuzaiCodeFrom %>" />
			</div>
			<div id="idShokuzaiCodeTextArea" class="left wrapTxtCodeFrom nodisp">
				<textarea id="txtShokuzaiCode" class="txtCode"><% = apstrShokuzaiCode %></textarea>
				<input type="hidden" id="txtShokuzaiCodeTemp" />
			</div>
			<div id="idShokuzaiCodeTextTo" class="left wrapTxtCodeTo">
				　～　
				<input type="text" id="txtShokuzaiCodeTo" class="txtAlphabet txtCode" maxlength="20"
				 value="<% = apstrShokuzaiCodeTo %>" disabled />
			</div>
			<div class="left">
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_VALUE%>"
					 value="<%=P_CON_SHITEI_METHOD_VALUE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_VALUE) %>
					 />値指定
				</label>
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 value="<%=P_CON_SHITEI_METHOD_MULTIPLE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_MULTIPLE) %>
					 />複数指定
				</label>
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 value="<%=P_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_PREFIX_SEARCH) %>
					 />前方一致
				</label>
				<label for="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>">
					<input type="radio" name="rdoShokuzaiCodeShiteiMethod"
					 id="rdoShokuzaiCodeShiteiMethod_<%=P_CON_SHITEI_METHOD_RANGE%>"
					 value="<%=P_CON_SHITEI_METHOD_RANGE%>"
					 <% = cfCompareToChecked(apintShokuzaiCodeMethod, P_CON_SHITEI_METHOD_RANGE) %>
					 />範囲指定
				</label>
			</div>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			食材名
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="txtShokuzaiName" class="txtName" maxlength="50"
			 value="<% = apstrShokuzaiName %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			規格
		</td>
		<td class="cell_field" colspan="3">
			＊
			<input type="text" id="txtKikaku" class="txtName" maxlength="20"
			 value="<% = apstrKikaku %>" />
			＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			大分類
		</td>
		<td class="cell_field" colspan="3">
			<select id="selDaiBunrui" style="width: 260px;">
			</select>
			<input type="hidden" id="selDaiBunrui_InitValue" value="<% = apintDaiBunrui %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			中分類
		</td>
		<td class="cell_field">
			<select id="selChuBunrui" style="width: 260px;">
			</select>
			<input type="hidden" id="selChuBunrui_InitValue"   value="<% = apintChuBunrui %>">
			<input type="hidden" id="selChuBunrui_IdDaiBunrui" value="selDaiBunrui">
		</td>
		<td class="cell_header">
			小分類
		</td>
		<td class="cell_field">
			<select id="selShoBunrui" style="width: 260px;">
			</select>
			<input type="hidden" id="selShoBunrui_InitValue"   value="<% = apintShoBunrui %>">
			<input type="hidden" id="selShoBunrui_IdDaiBunrui" value="selDaiBunrui">
			<input type="hidden" id="selShoBunrui_IdChuBunrui" value="selChuBunrui">
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'RegistStatus')">
				登録状況
			</span>
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoRegistStatus_<%=P_CON_REGIST_STATUS_ALL%>">
				<input type="radio" name="rdoRegistStatus"
				 id="rdoRegistStatus_<%=P_CON_REGIST_STATUS_ALL%>"
				 value="<%=P_CON_REGIST_STATUS_ALL%>"
				 <% = cfCompareToChecked(apintRegistStatus, P_CON_REGIST_STATUS_ALL) %>
				 />全て
			</label>
			<label for="rdoRegistStatus_<%=P_CON_REGIST_STATUS_REGISTERED%>">
				<input type="radio" name="rdoRegistStatus"
				 id="rdoRegistStatus_<%=P_CON_REGIST_STATUS_REGISTERED%>"
				 value="<%=P_CON_REGIST_STATUS_REGISTERED%>"
				 <% = cfCompareToChecked(apintRegistStatus, P_CON_REGIST_STATUS_REGISTERED) %>
				 />設定済
			</label>
			<label for="rdoRegistStatus_<%=P_CON_REGIST_STATUS_NONE%>">
				<input type="radio" name="rdoRegistStatus"
				 id="rdoRegistStatus_<%=P_CON_REGIST_STATUS_NONE%>"
				 value="<%=P_CON_REGIST_STATUS_NONE%>"
				 <% = cfCompareToChecked(apintRegistStatus, P_CON_REGIST_STATUS_NONE) %>
				 />未設定
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field" colspan="3">
			<select id="selDisplayCount" class="selNum3">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top: 20px;">
	<colgroup>
		<col width="100px">
		<col width="*">
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header cell_center" colspan="4">
			オーダーブック表示条件
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示パターン
		</td>
		<td class="cell_field" colspan="3">
			<%If apintDisplayPatternCnt > 0 Then%>
			<select id="selDisplayPattern" style="width:100%;">
				<%Call csMakeTblList(aparrDisplayPatternTbl, apintDisplayPatternCnt, 0, 1, apintDisplayPattern)%>
			</select>
			<%End If%>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			表示食材コード
		</td>
		<td class="cell_field" colspan="3">
			<label for="rdoDisplayCodeType_<%=P_CON_DISPLAY_CODE_TYPE_JISHA_CODE%>">
				<input type="radio" name="rdoDisplayCodeType"
				 id="rdoDisplayCodeType_<%=P_CON_DISPLAY_CODE_TYPE_JISHA_CODE%>"
				 value="<%=P_CON_DISPLAY_CODE_TYPE_JISHA_CODE%>"
				 <% = cfCompareToChecked(apintDisplayCodeType, P_CON_DISPLAY_CODE_TYPE_JISHA_CODE) %>
				 />自社コード
			</label>
			<label for="rdoDisplayCodeType_<%=P_CON_DISPLAY_CODE_TYPE_KIGYO_SHOKUZAI%>">
				<input type="radio" name="rdoDisplayCodeType"
				 id="rdoDisplayCodeType_<%=P_CON_DISPLAY_CODE_TYPE_KIGYO_SHOKUZAI%>"
				 value="<%=P_CON_DISPLAY_CODE_TYPE_KIGYO_SHOKUZAI%>"
				 <% = cfCompareToChecked(apintDisplayCodeType, P_CON_DISPLAY_CODE_TYPE_KIGYO_SHOKUZAI) %>
				 />企業食材コード
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			出力単位
		</td>
		<td class="cell_field" colspan="3">
			<label for="intOutputUnit_<%=P_CON_OUTPUT_UNIT_KIGYO%>">
				<input type="radio" name="intOutputUnit"
				 id="intOutputUnit_<%=P_CON_OUTPUT_UNIT_KIGYO%>"
				 value="<%=P_CON_OUTPUT_UNIT_KIGYO%>"
				 <% = cfCompareToChecked(apintOutputUnit, P_CON_OUTPUT_UNIT_KIGYO) %>
				 />企業単位
			</label>
			<label for="intOutputUnit_<%=P_CON_OUTPUT_UNIT_TEMPO%>">
				<input type="radio" name="intOutputUnit"
				 id="intOutputUnit_<%=P_CON_OUTPUT_UNIT_TEMPO%>"
				 value="<%=P_CON_OUTPUT_UNIT_TEMPO%>"
				 <% = cfCompareToChecked(apintOutputUnit, P_CON_OUTPUT_UNIT_TEMPO) %>
				 />店舗単位
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			基準日
		</td>
		<td class="cell_field" colspan="3">
			<select id="selKijunDate_Y">
				<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrKijunDate), NULL) %>
			</select>年
			<select id="selKijunDate_M">
				<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrKijunDate), NULL) %>
			</select>月
			<select id="selKijunDate_D">
				<% Call csMakeNumberList(1, 31, 2, cfDay(apstrKijunDate), NULL) %>
			</select>日
			<span id="idKijunDate_Weekday">　</span>
			<img name="imgKijunDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
		</td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" title="入力リセット" />
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_MstReferType"		name="Common_MstReferType"				value="<%= apintMstReferType %>">
	<input type="hidden" id="idSelect_Common_LogonShiiresakiCd"	name="Select_Common_LogonShiiresakiCd"	value="<%= aplngLogonShiiresakiCd %>">
	<input type="hidden" id="idSelect_Common_LogonEigyoshoCd"	name="Select_Common_LogonEigyoshoCd"	value="<%= apintLogonEigyoshoCd %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"		name="Select_Common_TenpoKubun"			value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"			name="Select_Common_KitenDay"			value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"			value="frmKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow"	value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide"	value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"	value="afAjaxSearch_EscapeSJIS" />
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
' PDFダウンロード用
'--------------------------------------------------
%>
<form name="frmPdfDownloadFile" action="pdfDownloadFile.asp" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName" value="<% = apstrLogName %>" />
	<input type="hidden" name="hidZipFile" value="">
	<input type="hidden" name="hidDLName" value="">
</form>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">明細テストレイヤー</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idUploadLayer" class="PopupWrapper" style="width: 600px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
		<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
			<div class="divTitleBox3">アップロード</div>
		</div>
	</div>
	<div id="idUploadLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1 divTitleBox1Red"><%'複数機能にまたがるので特別に赤%>
		<div class="divTitleBox2 divTitleBox2Red"><%'複数機能にまたがるので特別に赤%>
			<div class="divTitleBox3">アップロード履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%
'仕入先発注企業検索レイヤー用
Call csCreateShiiresakiHacchuKigyoSearchLayerHtml_TN(False)
%>

<%
End Sub
%>

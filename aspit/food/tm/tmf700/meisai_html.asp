<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	Dim xIdx
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div class="" width="100%">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:864px">
	<form name="frmKensaku">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
        <td class="cell_header">
            設定対象
        </td>
        <td class="cell_field">
			<%if (apintHachusakiExsistFlg = 1 and apintHachumotoExsistFlg = 1) then%>
			<%'発注先・発注元仕入先あり%>
				<input type="radio" value="0" name="rdoSetteiTaisyo" id="rdoSetteiTaisyo_0" checked>
	            <label for="rdoSetteiTaisyo_0"><%=apstrSetteiTaisyoMongonHachu%></label>
	            <br>
				<input type="radio" value="1" name="rdoSetteiTaisyo" id="rdoSetteiTaisyo_1">
	            <label for="rdoSetteiTaisyo_1"><%=apstrSetteiTaisyoMongonShiire%></label>
	        <%else%>
				<%if apintHachusakiExsistFlg = 1 then%>
				<%'発注先仕入先あり%>
		        	自社（<% = Session("wk_ComName") %>）⇒発注先仕入先
		        <%else%>
				<%'発注元仕入元あり%>
					発注元仕入先⇒自社（<% = Session("wk_ComName") %>）
		        <%end if%>
	        <%end if%>
	        <input type="hidden" id="idHachusakiExsistFlg" value="<%=apintHachusakiExsistFlg%>"/>
	        <input type="hidden" id="idHachumotoExsistFlg" value="<%=apintHachumotoExsistFlg%>"/>
        </td>
	</tr>
	</table>
	<table><tr><td>&nbsp;</td></tr></table>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
        <td class="cell_header cell_center" colspan="2">
        	<span id="spanSetteiTaisyoTitle"></span>
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            仕入先コード
        </td>
        <td class="cell_field">
            <span style="width:150px;">
	            <textarea name="txtShiiresakiCode" id="txtShiiresakiCode" rows="5" style="display:none;width:140px; ime-mode:disabled;"></textarea>
	            <input type="text" name="txtShiiresakiCode_From" id="txtShiiresakiCode_From" value="" maxlength="20" class="txtNum20" style="width:190px; ime-mode:disabled;">
            </span>
            <span style="vertical-align: top;">
	            &nbsp;～&nbsp;
	            <input type="text" name="txtShiiresakiCode_To" id="txtShiiresakiCode_To" value="" maxlength="20" class="txtNum20" style="width:190px; ime-mode:disabled;">
            </span>
            <input type="hidden" id="hidShiiresakiCodeMulti" name="hidShiiresakiCodeMulti" value="" >
            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_SMARTPHONE Then%>
                <br />
            <%End If%>
            <span style="vertical-align: top;">
            <input type="radio" value="0" name="rdoShiiresaki" id="rdoShiiresaki_0" checked>
            <label for="rdoShiiresaki_0">値指定</label>
            <input type="radio" value="1" name="rdoShiiresaki" id="rdoShiiresaki_1">
            <label for="rdoShiiresaki_1">複数指定</label>
            <input type="radio" value="2" name="rdoShiiresaki" id="rdoShiiresaki_2">
            <label for="rdoShiiresaki_2">前方一致</label>			
            <input type="radio" value="3" name="rdoShiiresaki" id="rdoShiiresaki_3">
            <label for="rdoShiiresaki_3">範囲指定</label>
            </span>
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            仕入先名
        </td>
        <td class="cell_field">
			＊<input type="text" name="txtShiiresakiMeisho" id="idShiiresakiMeisho" maxlength="50" style="width:300;" value=""/>＊
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            営業所名
        </td>
        <td class="cell_field">
			＊<input type="text" name="txtEigyosyoMeisho" id="idEigyosyoMeisho" maxlength="50" style="width:300;" value=""/>＊
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            営業所住所
        </td>
        <td class="cell_field">
			＊<input type="text" name="txtEigyosyoJyusyo" id="idEigyosyoJyusyo" maxlength="50" style="width:300;" value=""/>＊
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            取引設定
        </td>
        <td class="cell_field">
            <span style="vertical-align: top;">
            <input type="radio" value="0" name="rdoTorihikisaki" id="rdoTorihikisaki_0" checked>
            <label for="rdoTorihikisaki_0">全て</label>
            <input type="radio" value="1" name="rdoTorihikisaki" id="rdoTorihikisaki_1">
            <label for="rdoTorihikisaki_1">有り</label>
            <input type="radio" value="2" name="rdoTorihikisaki" id="rdoTorihikisaki_2">
            <label for="rdoTorihikisaki_2">無し</label>			
            </span>
        </td>
	</tr>
	<tr>
        <td class="cell_header">
            表示件数
        </td>
        <td class="cell_field">
            <select id="selMeisai_MaxCount" class="selNum3">
	        <% For xIdx = 0 To UBound(aparrMaxCount) %>
		        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(cfRequestToCInt("selMeisai_MaxCount",P_CON_MAX_COUNT_DEFAULT), aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
	        <% Next %>
	        </select>&nbsp;&nbsp;件
        </td>
	</tr>
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgSearchReset" class="img_button img_right" style="margin-top: 10px;"
	 alt="入力リセット" title="入力リセット" />
	 </form>
</div>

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
<div id="divMeisai" style="height:auto; width:900px;">
</div>
<%
'--------------------------------------------------
' 締設定レイヤー部
'--------------------------------------------------
%>
<div id="divShimeSetteiFrame" class="PopupWrapper divFrameClass" style="width:90%;">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;" >&gt;&gt;</div>
		<div style="float: left;"><span id="spanShimeSetteiLayerTitle">&nbsp;</span></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="PopupCloser img_right img_button" />
	</div>
	<div id="divShimeSetteiLayer" style="margin-top: 10px; ">	
	</div>
</div>
<%
End Sub
%>

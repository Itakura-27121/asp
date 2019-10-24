<!-- ShiiresakiHacchuShokuzaiSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : ShiiresakiHacchuShokuzaiSearch.asp
'*  機能概要        : 仕入先発注食材検索レイヤー(仕入先発注用)共通処理
'*  備考            : tn\common配下の食材検索共通関数から複写して作成
'*  更新履歴        : Rev 14.5.29　新規作成 by森川
'************************************************************************
'■定数宣言
'【オーダーブック】
Const G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_INCLUDE     = 1
Const G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_EXCLUDE     = 2
Const G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_ALL         = 0


Sub asCreateShiiresakiHacchuShokuzaiSearchLayerHtml_TNF070(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub asCreateShiiresakiHacchuShokuzaiSearchLayerHtml_TNF070
'*  機能概要    : 仕入先発注食材検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番目のレイヤになりうる場合True
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN" class="PopupWrapper<% = xSecond %> common_search_background" style="width:800px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left clsShiiresakiHacchuShokuzaiSearchTitle<% = xSecond %>_TN">明細追加食材検索</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	<br />
	<%'情報表示部%>
	<div>
	    <table style="width:500px; float:left;">
	    <colgroup>
			<col width="120px">
		    <col width="380px">
		</colgroup>
	    <tr>
	        <td nowrap class="cell_left">
	            納品先
	        </td>
	        <td class="cell_left">
	            <span id="idTNF070_ShokuzaiSearch_NouhinsakiKigyoLbl"></span>
	        </td>
	    </tr>
	    <tr>
	        <td nowrap class="cell_left">
	            発注先
	        </td>
	        <td class="cell_left">
	            <span id="idTNF070_ShokuzaiSearch_HacchusakiShiiresakiLbl"></span>
	        </td>
	    </tr>
	    <tr>
	        <td nowrap class="cell_left">
	            納品日
	        </td>
	        <td class="cell_left">
	            <span id="idTNF070_ShokuzaiSearch_NouhinbiLbl"></span>
	        </td>
	    </tr>
	    </table>
	</div>
	<br />
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN" class="clearfix">
			<table style="width:100%; float:left;">
			<colgroup>
				<col width="120px">
		        <col width="260px">
		        <col width="100px">
		        <col width="*">
			</colgroup>
			<tr>
				<td colspan="4" class="common_search_cell_header cell_center">食材検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					表示件数
				</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					<select id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_selDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					大分類
				</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					<select id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intDaiBunrui" 
					 name="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intDaiBunrui" style="width: 260px;">
			        </select>
			        <input type="hidden" id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intDaiBunrui_InitValue" value="0"/>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					中分類
				</td>
				<td class="common_search_cell_field" nowrap>
					<select id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intChuBunrui"
					 name="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intChuBunrui" style="width: 260px;">
			        </select>
			        <input type="hidden" id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intChuBunrui_InitValue" value="0"/>
			        <input type="hidden" id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intChuBunrui_IdDaiBunrui"
			         value="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intDaiBunrui">
				</td>
				<td class="common_search_cell_header" nowrap>
					小分類
				</td>
				<td class="common_search_cell_field" nowrap>
					<select id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intShoBunrui"
					 name="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intShoBunrui" style="width: 260px;">
			        </select>
			        <input type="hidden" id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intShoBunrui_InitValue" value="0" />
			        <input type="hidden"  id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intShoBunrui_IdDaiBunrui" 
			        value="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intDaiBunrui">
			        <input type="hidden"  id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intShoBunrui_IdChuBunrui"
			         value="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_intChuBunrui">
			        
				</td>
			</tr>
	        <tr>
		        <td class="common_search_cell_header" nowrap>
			        食材コード
		        </td>
		        <td class="common_search_cell_field" colspan="3" style="padding: 3px;" nowrap>
			        <div id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeText" class="left" style="width:170px;">
				        <input type="text" id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeFrom" class="txtAlphabet" maxlength="20"
				         style="width:155px;" />
			        </div>
			        <div id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTextArea" class="left nodisp" style="width: 170px;">
				        <textarea id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCode" style="width: 155px; height: 75px;" ></textarea>
				        <input type="hidden" id="strShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTemp" />
			        </div>
			        <div id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeTextTo" class="left" style="width:210px;">
				　        ～　
				        <input type="text" id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strShokuzaiCodeTo" class="txtAlphabet" maxlength="20"
				         style="width:160px;" disabled />
			        </div>
			        <div class="left">
				        <label for="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
					        <input type="radio" name="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod"
					         id="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
					         value="<%=G_CON_SHITEI_METHOD_VALUE%>" onclick="asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(this.value);"
					         checked
					         />値指定
				        </label>
				        <label for="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
					        <input type="radio" name="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod"
					         id="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
					         value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>" onclick="asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(this.value);"
					         />複数指定
				        </label>
				        <label for="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
					        <input type="radio" name="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod"
					         id="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
					         value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>" onclick="asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(this.value);"
					         />前方一致
				        </label>
				        <label for="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
					        <input type="radio" name="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod"
					         id="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_ShokuzaiCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
					         value="<%=G_CON_SHITEI_METHOD_RANGE%>" onclick="asChangeShiiresakiHacchuShokuzaiSearchCodeShiteiMethod(this.value);"
					         />範囲指定
				        </label>
			        </div>
		        </td>
	        </tr>
			<tr>
				<td class="common_search_cell_header" nowrap>
					キーワード
				</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					＊<input type="text" id="idShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_strKeyWord" maxlength="100" style="width:650px;">＊
				</td>
			</tr>
			<tr>
		        <td class="common_search_cell_header" nowrap>
			        オーダーブック
		        </td>
		        <td class="common_search_cell_field" colspan="3" nowrap>
			        <label for="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun_<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_INCLUDE%>">
				        <input type="radio" name="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun"
				         id="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun_<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_INCLUDE%>"
				         value="<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_INCLUDE%>"
				         checked
				         />含む
			        </label>
			        <label for="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun_<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_EXCLUDE%>">
				        <input type="radio" name="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun"
				         id="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun_<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_EXCLUDE%>"
				         value="<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_EXCLUDE%>"
				         />含まない
			        </label>
			        <label for="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun_<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_ALL%>">
				        <input type="radio" name="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun"
				         id="intShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_OrderBookKubun_<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_ALL%>"
				         value="<%=G_CON_SHIIRESAKI_HACCHU_SHOKUZAI_SEARCH_ORDERBOOK_KUBUN_ALL%>"
				         />全て
			        </label>
		        </td>
	        </tr>
	        <tr>
				<td class="common_search_cell_header" nowrap>
					取扱終了食材
				</td>
				<td class="common_search_cell_field" colspan="3" nowrap>
					<label for="blnShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_IncludeDiscon">
				        <input type="checkbox" id="blnShiiresakiHacchuShokuzaiSearch<% = xSecond %>_TN_IncludeDiscon" value="1" />含む
			        </label>
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<table width="100%">
	<tr>
	    <td align="center">
	        <div id="idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_MeisaiWrapper" style="margin-top:10px;"></div>
	    </td>
	</tr>
	</table>
	
	
	<%'コマンドボタン部%>
	<div id="idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idShiiresakiHacchuShokuzaiSearchArea<% = xSecond %>_TN_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub
%>

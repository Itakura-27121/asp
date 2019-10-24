<!-- KigyoShokuzaiSearch.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoShokuzaiSearch.asp
'*  機能概要        : 企業食材検索レイヤー(仕入先ログイン用)共通処理
'*  備考            : 
'*  更新履歴        : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'*                  : Rev 16.3.8   No.15_015 セレクトボックスの選択無し表示フラグ指定に対応 by 鈴木
'*                  : Rev 16.4.6   No.16_013 食材コードに複数指定と前方一致を追加・規格を追加 by 吉村
'*                  : Rev 19.1.8   No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************

Sub csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki
'*  機能概要    : 企業食材検索画面のHTMLを作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : Rev 14.8.6   No.13_023 アメイズ発注支援再構築 新規作成 by 吉村
'************************************************************************
    Call csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki_FlagNoSelect(vblnIsSecond, 1, 1)
End Sub

Sub csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki_FlagNoSelect(ByVal vblnIsSecond, ByVal vintDaibunruiFlagNoSelect, ByVal vintChubunruiFlagNoSelect)
'************************************************************************
'*  関数名      : Sub csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki_FlagNoSelect
'*  機能概要    : 企業食材検索画面のHTMLを作成（セレクトボックスの選択無し表示フラグ指定可能版）
'*  引数        : ByVal vblnIsSecond              : 二番名のレイヤになりうる場合True
'*              : ByVal vintDaibunruiFlagNoSelect : 大分類セレクト選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
'*              : ByVal vintChubunruiFlagNoSelect : 中分類セレクト選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(大分類)が選択無しの場合選択無しのみ)
'*  備考        :
'*  更新履歴    : Rev 16.3.8   No.15_015 新規作成 by 鈴木
'*              : Rev 16.4.6   No.16_013 食材コードに複数指定と前方一致を追加・規格を追加 by 吉村
'*              : Rev 19.1.8   No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
%>
<div id="idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki" class="PopupWrapper<% = xSecond %> common_search_background" style="width:700px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title clearfix">
		<div class="common_search_divArrow left">&gt;&gt;</div>
		<div class="left">食材選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button img_right PopupCloser<% = xSecond %>" alt="閉じる" title="閉じる">
	</div>
	
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form id="frmKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki" class="clearfix">
			<table style="width:100%; float:left;">
			<tr>
				<td colspan="4" class="common_search_cell_header">食材検索</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					表示件数
				</td>
				<td class="common_search_cell_field" colspan="3">
					<select id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" width="80px">
					大分類
				</td>
				<td class="common_search_cell_field" width="260px">
					<select id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd" class="sel_100per">
					</select>
					<input type="hidden" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd_ValueType"    value="<% = G_CON_S_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
                    <input type="hidden" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd_FlagNoSelect" value="<% = vintDaibunruiFlagNoSelect %>">
				</td>
				<td class="common_search_cell_header" width="*">
					中分類
				</td>
				<td class="common_search_cell_field" width="260px">
					<select id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd" class="sel_100per">
					</select>
					<input type="hidden" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd_ValueType"    value="<% = G_CON_S_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
					<input type="hidden" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd_IdDaiBunrui"  value="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intDaiBunruiCd">
                    <input type="hidden" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intChuBunruiCd_FlagNoSelect" value="<% = vintChubunruiFlagNoSelect %>">
				</td>
			</tr>
            <tr>
				<td class="common_search_cell_header">
					食材検索対象
				</td>
				<td class="common_search_cell_field" colspan="3">
                    <label for="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget_KigyoShokuzai">
					    <input type="radio" name="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget"
                         id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget_KigyoShokuzai" value="1"
                         />企業食材情報
                    </label>
                    <label for="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget_ShiiresakiShokuzai">
					    <input type="radio" name="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget"
                         id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intShokuzaiSearchTarget_ShiiresakiShokuzai" value="2" checked
                         />仕入先食材情報
                    </label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					食材コード
				</td>
				<td class="common_search_cell_field" colspan="3">
					<textarea id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCode" class="txtDisabled" style="display:none; ime-mode: disabled; width: 117px; height: 75px; vertical-align: middle;"></textarea>
					<input type="hidden" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTemp" />
					<input type="text" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeFrom" maxlength="13" class="txtNum13">
					～
					<input type="text" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strCodeTo" maxlength="13" class="txtNum13">
					
					<label for="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>">
						<input type="radio" name="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod"
						 id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE%>"
						 value="<%=G_CON_SHITEI_METHOD_VALUE%>"
						 checked
						 />値指定
					</label>
					<label for="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>">
						<input type="radio" name="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod"
						 id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
						 value="<%=G_CON_SHITEI_METHOD_MULTIPLE%>"
						 />複数指定
					</label>
					<label for="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>">
						<input type="radio" name="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod"
						 id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
						 value="<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>"
						 />前方一致
					</label>
					<label for="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>">
						<input type="radio" name="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod"
						 id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_intCodeShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE%>"
						 value="<%=G_CON_SHITEI_METHOD_RANGE%>"
						 />範囲指定
					</label>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					食材名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strName" maxlength="50" style="width:230px;" value="">＊
				</td>
				<td class="common_search_cell_header">
					規格
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" id="idKigyoShokuzaiSearch<% = xSecond %>_Shiiresaki_strKikaku" maxlength="20" style="width:230px;" value="">＊
				</td>
			</tr>
			</table>
		</form>
	</div>
	
	<%'明細部%>
	<div id="idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_MeisaiWrapper" style="width:100%; margin-top:10px;"></div>
	
	<%'コマンドボタン部%>
	<div id="idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" id="idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnClear" alt="クリア" title="クリア" />
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" id="idKigyoShokuzaiSearchArea<% = xSecond %>_Shiiresaki_btnSearch" alt="検索" title="検索" />
			</td>
		</tr>
		</table>
	</div>
</div>
<%
End Sub


Sub csCreateKigyoShokuzaiSearchLayerHtml_NoFrame_Shiiresaki(ByVal vblnIsSecond)
'************************************************************************
'*  関数名      : Sub csCreateKigyoShokuzaiSearchLayerHtml_NoFrame_Shiiresaki
'*  機能概要    : 企業食材検索画面のHTMLを作成（フレームなし画面向けに見た目を調整）
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*  備考        :
'*  更新履歴    : （未実装・必要になってから作成してください。）
'************************************************************************
	Call csCreateKigyoShokuzaiSearchLayerHtml_Shiiresaki(vblnIsSecond)
End Sub
%>

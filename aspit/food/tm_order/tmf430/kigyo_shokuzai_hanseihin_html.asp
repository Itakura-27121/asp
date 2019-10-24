<!-- kigyo_shokuzai_hanseihin_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_KigyoShokuzaiHanseihin()
'************************************************************************
'*  関数名      : Sub asCreateHtml_KigyoShokuzaiHanseihin()
'*  機能概要    : 企業食材マスタ(半製品)画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 14. 4.15 商品ｽﾃｰﾀｽ「却下」を考慮、半製品取扱開始日・終了日の項目追加 by 安田
'*              : Rev 14. 8.20 「半製品取扱開始日・終了日」の表示対応 by 末永
'*              : Rev 18.7.11  No.18_027 小分け対象区分 追加対応 by 松尾み
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 食材名称登録ルールの内容表示部
'--------------------------------------------------
%>
<table id="idShokuzaiNamingRule" class="tblShokuzaiNamingRule nodisp">
<tr>
	<td valign="top" id="idRuleInfomation">
		<%
		Call asCreateHtml_RuleInfomation()
		%>
	</td>
</tr>
</table>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
<form name="frmMeisai" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<div id="divTab">
		<table width="160px" class="tbl_TabHead" id="tab_Main">
		<tr>
			<td class="cell_tab cell_tab_on cell_center cell_tab" id="cellMain" nowrap>基本情報</td>
		</tr>
		</table>
		<table width="160px" class="tbl_TabHead" id="tab_Use">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellUse" nowrap>食材使用設定情報</td>
		</tr>
		</table>
		<table width="160px" class="tbl_TabHead" id="tab_Recipe">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellRecipe" nowrap>レシピ情報</td>
		</tr>
		</table>
		<table width="160px" class="tbl_TabHead" id="tab_Haisou">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cellHaisou" nowrap>配送部門情報</td>
		</tr>
		</table>
		<table width="740px" style="clear:both;">
		<tr>
			<td style="height: 5px; background-color: #ff3333; font-size: 1pt;">&nbsp</td>
		</tr>
		</table>
	</div>
	<%'基本設定タブ--------------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divMain">
		<%
		Call asCreateHtml_ButtonTable_KigyoShokuzaiHanseihin()
		%>
		
		<table class="tblTabMeisai">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2">
				企業食材コード
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiCd", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				企業食材ｶﾅ名称
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KigyoShokuzaiKanaName", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				半製品区分
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinKubun", P_CON_HTML_TYPE_READ_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				大分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("DaiBunrui", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				中分類
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ChuBunrui", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShiireKubun')">
					仕入区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShiireKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'KeihiKubun')">
					経費区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("KeihiKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>
					棚番
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("TanabanKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ShohinKubun')">
					PB/NB区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("ShohinKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% If apintSpecialFormatKubun = 1 Or apintSpecialFormatKubun = 2 Then %>
		<tr>
			<td class="cell_header2">
				<span>
					自社管理項目
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("JishaKanriKoumoku", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% End If %>
		<% If apintSpecialFormatKubun = 2 Then %>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'LossKanriTaishoKubun')">
					ロス管理対象区分
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("LossKanriTaishoKubun", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<% End If %>
		</table>
		
		<%'基本設定タブ（半製品情報）----------------------------------------------------------------------------%>
		<table class="tblTabMeisai" style="margin-top: 15px;">
		<colgroup>
			<col width="150px">
			<col width="*">
		</colgroup>
		<tr>
			<td class="cell_header2 cell_center" colspan="2">
				半製品情報
			</td>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="tanka_new">新</span>半製品開始日
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHanseihinBeginDate", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				半製品原価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("OldHanseihinGenka", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2 cell_header_tanka">
				<span class="tanka_new">新</span>半製品原価
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("NewHanseihinGenka", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span class="spanDescriptionLink" onclick="cfShowDescription(this, 'ZaikoTani')">
					在庫単位（単価単位）
				</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinZaikoTani", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<%If apintHanseihinUsableDateDisp Then%>
		<tr>
			<td class="cell_header2">
				<span>取扱開始日</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinUsableBeginDateFrom", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<tr>
			<td class="cell_header2">
				<span>取扱終了日</span>
			</td>
			<%
			Call asCreateHtml_TableCell_MainTab("HanseihinUsableBeginDateTo", P_CON_HTML_TYPE_EDITABLE_ONLY, 1)
			%>
		</tr>
		<%End If%>
		</table>
		
		<%
		Call asCreateHtml_ButtonTable_KigyoShokuzaiHanseihin()
		%>
	</div>
	<%'基本設定タブ------------------------------------------------------------------------------------------ここまで%>
	
	<%'食材使用設定情報タブ------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divUse">
		<%
		Call asCreateHtml_UseTab()
		%>
	</div>
	<%'食材使用設定情報タブ----------------------------------------------------------------------------------ここまで%>
	
	<%'レシピ情報タブ------------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divRecipe">
		<%
		Call asCreateHtml_RecipeTab()
		%>
	</div>
	<%'レシピ情報タブ----------------------------------------------------------------------------------------ここまで%>
	
	<%'配送部門情報タブ----------------------------------------------------------------------------------------------%>
	<div class="divTabMeisai" id="divHaisou">
		<%
		Call asCreateHtml_HaisouTab()
		%>
	</div>
	<%'配送部門情報タブ--------------------------------------------------------------------------------------ここまで%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="frmMeisai" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'処理判断用hidden項目%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = P_CON_SHORI_MODE_CONFIRM %>" />
	<input type="hidden" id="hidBeforeShoriMode" name="hidBeforeShoriMode" value="<% = P_CON_SHORI_MODE_KIGYO_SHOKUZAI_HANSEIHIN %>" />
	<input type="hidden" id="hidCommandName" name="hidCommandName" />
	<%'引継用hidden項目%>
	<%Call asCreateHtml_ModuleCommonHidden()%>
</form>
</div>

<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
Call asCreateHtml_OptionalHaisouPatternLayer
%>

<%
End Sub

Sub asCreateHtml_ButtonTable_KigyoShokuzaiHanseihin()
'************************************************************************
'*  関数名      : Sub asCreateHtml_ButtonTable_KigyoShokuzaiHanseihin()
'*  機能概要    : 企業食材マスタ(半製品)画面のボタンテーブルのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	If apintReadOnly < 1 Then
%>
		<table class="tblTabMeisai" style="margin: 1px;">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" />
			</td>
		</tr>
		</table>
<%
	End If
End Sub
%>

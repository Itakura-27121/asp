<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14.7.7 「商品情報管理区分」の表示対応 by 森川
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 情報表示部
'--------------------------------------------------
%>
<% If apblnConst_DebugMode = true Then %>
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
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:800px">
<form name="frmJyoken" id="idFrmJyoken" action="../tmf480/default.asp" method="POST" target="_self" onsubmit="return false">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="16%">
		<col width="*">
	</colgroup>
	<tr>
	    <td class="cell_header2">
			表示件数
		</td>
		<td class="cell_field">
			<select id="idselMaxCount" name="selMaxCount" style="width:50px;">
			    <option value="5">5</option>
			    <option value="10">10</option>
			    <option value="15" selected>15</option>
			    <option value="20">20</option>
			    <option value="25">25</option>
			    <option value="50">50</option>
			    <option value="100">100</option>
			</select>
			&nbsp&nbsp 件
		</td>
	    </td>
	</tr>
	<tr>
		<td class="cell_header2" rowspan="4">
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'Ichiran_Search')">
                検索条件
            </span>
		</td>
		<td class="cell_field">
			<input type="checkbox" name="chkKensaku_<%=P_CON_MEISAI_KENSAKU_KIGYOU %>" id="chkKensaku_<%=P_CON_MEISAI_KENSAKU_KIGYOU %>">
			    <label for="chkKensaku_<%=P_CON_MEISAI_KENSAKU_KIGYOU %>">企業食材　（業者と取引がある食材の表示）</label>
	    </td>
	 </tr>
	 <tr>
	    <td class="cell_field"> 
	        <input type="checkbox" name="chkKensaku_<%=P_CON_MEISAI_KENSAKU_USED %>" id="chkKensaku_<%=P_CON_MEISAI_KENSAKU_USED %>">
	            <label for="chkKensaku_<%=P_CON_MEISAI_KENSAKU_USED %>">使用分　（使用可能な食材の表示）</label><br>
	        <input type="checkbox" name="chkKensaku_<%=P_CON_MEISAI_KENSAKU_UNUSED %>" id="chkKensaku_<%=P_CON_MEISAI_KENSAKU_UNUSED %>">
	            <label for="chkKensaku_<%=P_CON_MEISAI_KENSAKU_UNUSED %>">未使用分　（現在取り扱いできない食材の表示）</label><br>
	        <input type="checkbox" name="chkKensaku_<%=P_CON_MEISAI_KENSAKU_ALLUNUSED %>" id="chkKensaku_<%=P_CON_MEISAI_KENSAKU_ALLUNUSED %>">
	            <label for="chkKensaku_<%=P_CON_MEISAI_KENSAKU_ALLUNUSED %>">全店未使用分　（全店舗で未使用の食材の表示）</label>
	    </td>
	 </tr>
	 <tr>
	    <td class="cell_field">
	        <input type="checkbox" name="chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_UNMATCH %>" id="chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_UNMATCH %>">
	            <label for="chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_UNMATCH %>">単価ｱﾝﾏｯﾁ食材の表示</label>
	    </td>
	 </tr>
	 <tr>
	    <td class="cell_field">
	        <input type="checkbox" name="chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_ZERO %>" id="chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_ZERO %>">
	            <label for="chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_ZERO %>">単価０円の食材の表示</label>
	    </td>
	</tr>
	<tr>
		<td class="cell_header_search ShiiresakiSearchAreaOpener">
			仕入先名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		</td>
		<td class="cell_field">
			<select id="idShiiresakiSelector" name="selShiiresaki" style="width:305px;">
			</select>
			<input type="hidden" id="idShiiresakiSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idShiiresakiSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idShiiresakiSelector_ValueType"     value="<% = G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idShiiresakiSelector_FlagRefineOnlyKigyo" value="1">
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			大分類名
		</td>
		<td class="cell_field">
			<select id="idDaibunruiSelector" name="selDaibunrui" style="width:305px;">
			</select>
			<input type="hidden" id="idDaibunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idDaibunruiSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idDaibunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header2">
			中分類名
		</td>
		<td class="cell_field">
			<select id="idChuBunruiSelector" name="selChuBunrui" style="width:305px;">
			</select>
			<input type="hidden" id="idChuBunruiSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idChuBunruiSelector_FlagNoSelect" value="2">
			<input type="hidden" id="idChuBunruiSelector_ValueType"    value="<% = G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"  value="idDaibunruiSelector">
		</td>
	</tr>
	    <td class="cell_header2">
			企業食材コード
		</td>
		<td class="cell_field" nowrap>
		    <div class="left">
	            <textarea name="FoodCode" id="idFoodCode_Multi" rows="3" style="display:none; width:140px; ime-mode:disabled;"></textarea>
	            <input type="text" id="idFoodCode_From" name="FoodCode_From" style="ime-mode:disabled; width:140px;" maxlength="13">
	        </div>
	        <div class="left">
	            <label>&nbsp～&nbsp</label>
	            <input type="text" id="idFoodCode_To" name="FoodCode_To" style="ime-mode:disabled; width:140px;" maxlength="13">
		        <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_VALUE %>" value="<%=P_CON_FOODRANGE_VALUE %>" checked>
			        <label for="rdoFoodRange_<%=P_CON_FOODRANGE_VALUE %>">値指定</label>
			    <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_MULTI %>" value="<%=P_CON_FOODRANGE_MULTI %>">
			        <label for="rdoFoodRange_<%=P_CON_FOODRANGE_MULTI %>">複数指定</label>
			    <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_FRONTMATCH %>" value="<%=P_CON_FOODRANGE_FRONTMATCH %>">
			        <label for="rdoFoodRange_<%=P_CON_FOODRANGE_FRONTMATCH %>">前方一致</label>
			    <input type="radio" name="rdoFoodRange" id="rdoFoodRange_<%=P_CON_FOODRANGE_FANGE %>" value="<%=P_CON_FOODRANGE_FANGE %>">
			        <label for="rdoFoodRange_<%=P_CON_FOODRANGE_FANGE %>">範囲指定</label>
			 </div> 
		</td>
	</tr>
	<tr>
	    <td class="cell_header2">
			企業食材名称
		</td>
		<td class="cell_field">
		    <label>＊</label>
		    <input type="text" id="idFoodName" name="FoodName" style="width:360px" maxlength="50">
		    <label>＊</label>
		</td>
	</tr>
	</table>
	
	<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" alt="入力リセット" class="img_right img_button" style="margin-top:5px">
		
	<%'■hidden項目 %>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku">
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow">
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide">
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS">
	
	<input type="hidden" id="hidFoodCode_Multi" name="hidFoodCode_Multi">   <!--複数食材選択時のチェック処理で使用-->
	<input type="hidden" id="hidPageHoukou"     name="hidPageHoukou">       <!--ページ方向（Ajax受け渡し) -->
	<input type="hidden" id="hidMaxCount"       name="hidMaxCount">         <!--表示件数（Ajax受け渡し) -->
	<input type="hidden" id="hidPlayMode"       name="hidPlayMode">         <!--検索実行モード(0:検索実行押下 1:ダウンロード押下)-->
	<input type="hidden" id="hidShowMeisai"     name="hidShowMeisai">       <!--明細表示判断(0:明細非表示 1:明細表示)-->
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
<div id="divMeisai" style="height:auto;">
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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



<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 15.3.6 新在庫棚卸管理システム対応 by 森川
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
If apblnConst_DebugMode Then
%>
▼情報表示部DIV▼<br>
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
<%
End If
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<form id="frmKensaku" name="frmKensaku">
<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:650px">
<table width="100%">
<tr><td>
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<% 
	If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then 
	    Select Case apintFcMode
	    Case  G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER
	    'FCｼﾞｰ､FCｻﾞｰログイン時：企業セレクトあり
	%>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpener" nowrap>
			<% = cfIIf(apintFcMode = G_CON_FC_MODE_SEE, "企業名(R)", "企業名(E)") %>
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idKigyoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			
			<select id="idKigyoSelector" name="selKigyo" class="sel_100per" onchange="asOnChangeKigyoSelect();">
			</select>
			<input type="hidden" id="idKigyoSelector_InitValue"    value="<% = 0 %>">
			<input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
			<input type="hidden" id="idKigyoSelector_ValueType"     value="<% =G_CON_KIGYO_SELECT_VALUE_TYPE_CODE %>">
			<input type="hidden" id="idKigyoSelector_DataFilterKubun"  value="<%=G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION %>" />
		</td>
	</tr>
	<%  End Select %>
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			<input type="hidden" class="LayerTop" value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			<input type="hidden" id="idTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
			<%If apintFcMode = G_CON_FC_MODE_SVR Then  'SVRﾛｸﾞｲﾝ時もM_在庫ｺﾝﾄﾛｰﾙの値で絞り込み%>
			<input type="hidden" id="idKigyoSelector_DataFilterKubun"  value="<%=G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION %>" />
			<%End If %>
		</td>
	</tr>
	<%
	Else
	    '店舗ログイン時：店舗セレクト非表示
	%>
		<input type="hidden" id="idTenpoSelector"  name="selTenpo" value="<%= apintTenpoIndex%>">
		<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<% = aplngLogonKigyoCd %>">
	<%
	End If
	%>
	
	<tr>
		<td class="cell_header">
		    第一キー
		</td>
		<td class="cell_field">
			<label for="intHeaderKey1_<%=P_CON_HEADER_KEY_TENPO%>">
				<input type="radio" name="intHeaderKey1"
				 id="intHeaderKey1_<%=P_CON_HEADER_KEY_TENPO%>"
				 value="<%=P_CON_HEADER_KEY_TENPO%>"
				 <% = cfCompareToChecked(apintHeaderKey_1, P_CON_HEADER_KEY_TENPO) %>
				 />店舗
			</label>
			<%
			If apblnBumonExist Then
			'部門マスタが存在する場合のみ表示
			%>
			<label for="intHeaderKey1_<%=P_CON_HEADER_KEY_TENPOBUMON%>">
				<input type="radio" name="intHeaderKey1"
				 id="intHeaderKey1_<%=P_CON_HEADER_KEY_TENPOBUMON%>"
				 value="<%=P_CON_HEADER_KEY_TENPOBUMON%>"
				 <% = cfCompareToChecked(apintHeaderKey_1, P_CON_HEADER_KEY_TENPOBUMON) %>
				 /><%=CfIIf(apintLogonKubun = P_CON_LOGON_KUBUN_HONBU, "店舗","") %>部門
			</label>
			<%
			End If
			%>
			<label for="intHeaderKey1_<%=P_CON_HEADER_KEY_KAMOKU%>">
				<input type="radio" name="intHeaderKey1"
				 id="intHeaderKey1_<%=P_CON_HEADER_KEY_KAMOKU%>"
				 value="<%=P_CON_HEADER_KEY_KAMOKU%>"
				 <% = cfCompareToChecked(apintHeaderKey_1, P_CON_HEADER_KEY_KAMOKU) %>
				 />科目
			</label>
			<label for="intHeaderKey1_<%=P_CON_HEADER_KEY_DAIBUNRUI%>">
				<input type="radio" name="intHeaderKey1"
				 id="intHeaderKey1_<%=P_CON_HEADER_KEY_DAIBUNRUI%>"
				 value="<%=P_CON_HEADER_KEY_DAIBUNRUI%>"
				 <% = cfCompareToChecked(apintHeaderKey_1, P_CON_HEADER_KEY_DAIBUNRUI) %>
				 />大分類
			</label>
			<label for="blnIsKaiPage">
			    <input type="checkbox" id="blnIsKaiPage" value="1" <% = cfIIf(apblnIsKaiPage, "checked", "") %> 
			    />改ページする
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
		    第二キー
		</td>
		<td class="cell_field">
		    <label for="intHeaderKey2_<%=P_CON_HEADER_KEY_NONE%>">
				<input type="radio" name="intHeaderKey2"
				 id="intHeaderKey2_<%=P_CON_HEADER_KEY_NONE%>"
				 value="<%=P_CON_HEADER_KEY_NONE%>"
				 <% = cfCompareToChecked(apintHeaderKey_2, P_CON_HEADER_KEY_NONE) %>
				 />無し
			</label>
			<%
			If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
			'本部ログイン時のみ表示
			%>
			<label for="intHeaderKey2_<%=P_CON_HEADER_KEY_TENPO%>" class="nodisp">
				<input type="radio" name="intHeaderKey2" class="nodisp"
				 id="intHeaderKey2_<%=P_CON_HEADER_KEY_TENPO%>"
				 value="<%=P_CON_HEADER_KEY_TENPO%>"
				 <% = cfCompareToChecked(apintHeaderKey_2, P_CON_HEADER_KEY_TENPO) %>
				 />店舗
			</label>
			<%
			End If
			%>
			<%
			If apblnBumonExist Then
			'部門マスタが存在する場合のみ表示
			%>
			<label for="intHeaderKey2_<%=P_CON_HEADER_KEY_BUMON%>" >
				<input type="radio" name="intHeaderKey2"
				 id="intHeaderKey2_<%=P_CON_HEADER_KEY_BUMON%>"
				 value="<%=P_CON_HEADER_KEY_BUMON%>"
				 <% = cfCompareToChecked(apintHeaderKey_2, P_CON_HEADER_KEY_BUMON) %>
				 />部門
			</label>
			<label for="intHeaderKey2_<%=P_CON_HEADER_KEY_TENPOBUMON%>">
			    <input type="radio" name="intHeaderKey2"
			     id="intHeaderKey2_<%=P_CON_HEADER_KEY_TENPOBUMON%>"
			     value="<%=P_CON_HEADER_KEY_TENPOBUMON%>"
			     <% = cfCompareToChecked(apintHeaderKey_2, P_CON_HEADER_KEY_TENPOBUMON) %>
			     /><%=CfIIf(apintLogonKubun = P_CON_LOGON_KUBUN_HONBU, "店舗","") %>部門
			</label>
			<%
			End If
			%>
			<label for="intHeaderKey2_<%=P_CON_HEADER_KEY_KAMOKU%>">
				<input type="radio" name="intHeaderKey2"
				 id="intHeaderKey2_<%=P_CON_HEADER_KEY_KAMOKU%>"
				 value="<%=P_CON_HEADER_KEY_KAMOKU%>"
				 <% = cfCompareToChecked(apintHeaderKey_2, P_CON_HEADER_KEY_KAMOKU) %>
				 />科目
			</label>
			<label for="intHeaderKey2_<%=P_CON_HEADER_KEY_DAIBUNRUI%>">
				<input type="radio" name="intHeaderKey2"
				 id="intHeaderKey2_<%=P_CON_HEADER_KEY_DAIBUNRUI%>"
				 value="<%=P_CON_HEADER_KEY_DAIBUNRUI%>"
				 <% = cfCompareToChecked(apintHeaderKey_2, P_CON_HEADER_KEY_DAIBUNRUI) %>
				 />大分類
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
		    第三キー
		</td>
		<td class="cell_field">
		    <label for="intHeaderKey3_<%=P_CON_HEADER_KEY_NONE%>">
				<input type="radio" name="intHeaderKey3"
				 id="intHeaderKey3_<%=P_CON_HEADER_KEY_NONE%>"
				 value="<%=P_CON_HEADER_KEY_NONE%>"
				 <% = cfCompareToChecked(apintHeaderKey_3, P_CON_HEADER_KEY_NONE) %>
				 />無し
			</label>
			<%
			If apintLogonKubun = P_CON_LOGON_KUBUN_HONBU Then
			'本部ログイン時のみ表示
			%>
			<label for="intHeaderKey3_<%=P_CON_HEADER_KEY_TENPO%>" class="nodisp HeaderKey3">
				<input type="radio" name="intHeaderKey3" class="nodisp HeaderKey3"
				 id="intHeaderKey3_<%=P_CON_HEADER_KEY_TENPO%>"
				 value="<%=P_CON_HEADER_KEY_TENPO%>"
				 <% = cfCompareToChecked(apintHeaderKey_3, P_CON_HEADER_KEY_TENPO) %>
				 />店舗
			</label>
			<%
			End If
			%>
			<%
			If apblnBumonExist Then
			'部門マスタが存在する場合のみ表示
			%>
			<label for="intHeaderKey3_<%=P_CON_HEADER_KEY_TENPOBUMON%>" class="nodisp HeaderKey3">
				<input type="radio" name="intHeaderKey3" class="nodisp HeaderKey3"
				 id="intHeaderKey3_<%=P_CON_HEADER_KEY_TENPOBUMON%>"
				 value="<%=P_CON_HEADER_KEY_TENPOBUMON%>"
				 <% = cfCompareToChecked(apintHeaderKey_3, P_CON_HEADER_KEY_TENPOBUMON) %>
				 /><%=CfIIf(apintLogonKubun = P_CON_LOGON_KUBUN_HONBU, "店舗","") %>部門
			</label>
			<%
			End If
			%>
			<label for="intHeaderKey3_<%=P_CON_HEADER_KEY_DAIBUNRUI%>" class="nodisp HeaderKey3">
				<input type="radio" name="intHeaderKey3" class="nodisp HeaderKey3"
				 id="intHeaderKey3_<%=P_CON_HEADER_KEY_DAIBUNRUI%>"
				 value="<%=P_CON_HEADER_KEY_DAIBUNRUI%>"
				 <% = cfCompareToChecked(apintHeaderKey_3, P_CON_HEADER_KEY_DAIBUNRUI) %>
				 />大分類
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="2">
			対象期間
		</td>
		<td class="cell_field">
		    <label for="intKikanShiteiKubun_<%=P_CON_KIKANSHITEI_KUBUN_GATSUDO%>">
				<input type="radio" name="intKikanShiteiKubun"
				 id="intKikanShiteiKubun_<%=P_CON_KIKANSHITEI_KUBUN_GATSUDO%>"
				 value="<%=P_CON_KIKANSHITEI_KUBUN_GATSUDO%>"
				 <% = cfCompareToChecked(apintKikanShiteiKubun, P_CON_KIKANSHITEI_KUBUN_GATSUDO) %>
				 />月度
			</label>
			<label for="intKikanShiteiKubun_<%=P_CON_KIKANSHITEI_KUBUN_RANGE%>">
				<input type="radio" name="intKikanShiteiKubun"
				 id="intKikanShiteiKubun_<%=P_CON_KIKANSHITEI_KUBUN_RANGE%>"
				 value="<%=P_CON_KIKANSHITEI_KUBUN_RANGE%>"
				 <% = cfCompareToChecked(apintKikanShiteiKubun, P_CON_KIKANSHITEI_KUBUN_RANGE) %>
				 />日付範囲
			</label>
		</td>
	</tr>
	<tr>
	    <td style="padding:0px;border:0px;">
	        <div id ="TaishoKikan">
	        <%Call asCreateHtml_TaishoKikan()%>
	        </div>
	    </td>
	</tr>
	<%If apblnTheoreticalValueFlg Then %>
	<tr>
	    <td class="cell_header">
			実棚未入力食材
		</td>
	    <td class="cell_field" >
			<label for="intNotInputDisplay_<%=P_CON_NOTINPUT_IGNORE%>">
			    <input type="radio" name="intNotInputDisplay"
			     id="intNotInputDisplay_<%=P_CON_NOTINPUT_IGNORE%>"
			     value="<%=P_CON_NOTINPUT_IGNORE%>"
			     />集計値に含まない
			</label>
			<label for="intNotInputDisplay_<%=P_CON_NOTINPUT_THEORETICAL_VALUE%>">
			    <input type="radio" name="intNotInputDisplay"
			     id="intNotInputDisplay_<%=P_CON_NOTINPUT_THEORETICAL_VALUE%>"
			     value="<%=P_CON_NOTINPUT_THEORETICAL_VALUE%>"
			     checked
			     />集計値に含む（理論値で表示）
			</label>
		</td>
	</tr>
	<%End If%>
	<tr>
		<td class="cell_header">
			出力フォーマット
		</td>
		<td class="cell_field">
		    <label for="intOutputFormat_<%=P_CON_OUTPUT_FORMAT_YOKO%>">
				<input type="radio" name="intOutputFormat"
				 id="intOutputFormat_<%=P_CON_OUTPUT_FORMAT_YOKO%>"
				 value="<%=P_CON_OUTPUT_FORMAT_YOKO%>"
				 <% = cfCompareToChecked(apintOutputFormat, P_CON_OUTPUT_FORMAT_YOKO) %>
				 />実在庫理論在庫比較(従来レイアウト)
			</label>
			<label for="intOutputFormat_<%=P_CON_OUTPUT_FORMAT_TATE%>">
				<input type="radio" name="intOutputFormat"
				 id="intOutputFormat_<%=P_CON_OUTPUT_FORMAT_TATE%>"
				 value="<%=P_CON_OUTPUT_FORMAT_TATE%>"
				 <% = cfCompareToChecked(apintOutputFormat, P_CON_OUTPUT_FORMAT_TATE) %>
				 />使用金額一覧
			</label>
		</td>
	</tr>
	</table>
</td></tr>
<tr><td>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
</td></tr>
</table>
	
	
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmKensaku" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	
	<%'帳票設定%>
    <input type="hidden" id="hidPage" />
    <input type="hidden" id="hidDate" />
    <input type="hidden" id="hidTime" />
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
' 明細表示部
'--------------------------------------------------
%>
<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
'企業検索レイヤー用
Call csCreateKigyoSearchLayerHtml_Param(False)
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)
%>


<%
End Sub
%>

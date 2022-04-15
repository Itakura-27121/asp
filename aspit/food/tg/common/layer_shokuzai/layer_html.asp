<!-- Rev 15.2.11 layer_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<%
Sub csCreateHtml_SyokuzaiSearchLayer(vintSelKensu)
'************************************************************************
'*  関数名		: Sub csCreateHtml_SyokuzaiSearchLayer()
'*  機能概要	: レイヤーのHTMLを出力する(食材検索)
'*  引数		: vintSelKensu : 表示件数
'*  備考		:
'*  更新履歴	: Rev 15.2.11 新規作成 by 末永
'*				: Rev 22.4.15 No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
	'【検索条件区分値】
	'--半製品区分
	Const CON_HANSEIHIN_KBN_ALL				= 0 '-- 全て
	Const CON_HANSEIHIN_KBN_SHOKUZAI		= 1 '-- 食材のみ
	Const CON_HANSEIHIN_KBN_HANSEIHIN		= 2 '-- 半製品のみ

	'--発注仕入取扱食材
	Const CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU	= 0 '-- 取扱中
	Const CON_HACCHUU_SHIIRE_SHOKUZAI_ALL				= 1 '-- 全て
	Const CON_HACCHUU_SHIIRE_SHOKUZAI_SHUURYOU			= 2 '-- 取扱終了
	'-- 食材ｺｰﾄﾞ
	Const CON_MEISAI_SYOKUZAI_VALUE 		= 1	'-- 値指定
	Const CON_MEISAI_SYOKUZAI_VALUES		= 2	'-- 複数指定
	Const CON_MEISAI_SYOKUZAI_FRONTMATCH	= 3	'-- 前方一致
	Const CON_MEISAI_SYOKUZAI_FANGE			= 4	'-- 範囲指定
	
	Dim xIdx

	Dim xSecond

%>

<div id="idDivFurikaeHonbuTankaFlg" style="display:none">
   <input type="hidden" id="idFurikaeHonbuTankaFlg"/>
</div>
<div id="idSyokuzaiSearchLayer" class="PopupWrapper" style="width: 900px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">食材検索</div>
		</div>
	</div>
	<div id="idSyokuzaiSearchLayerMeisaiMessage" style="margin-top: 10px;"></div>
	<br>
<table class="tbl_radius tbl_shadow tbl_border" width="100%">
<colgroup>
	<col width="*">
</colgroup>
    <tr>
        <td class="sub_cell_header cell_center">検索条件</td>
    </tr>
</table>

<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	    <colgroup>
		    <col width="20%">
		    <col width="40%">
		    <col width="10%">
		    <col width="*">

	    </colgroup>
	     <tr>
            <td class="cell_header">表示件数</td>
            <td class="cell_field" colspan="3">
                <select id="idSelKensu" name="selKensu" class="selNum4">
				        <% For xIdx = 5 To 25 Step 5 %>
					        <option value="<%= xIdx %>" <%= cfCompareToSelected(xIdx, vintSelKensu) %>><%= xIdx %></option>
				        <% Next %>
					    <option value="50"	<%= cfCompareToSelected(50, vintSelKensu) %>>50</option>
					    <option value="100"	<%= cfCompareToSelected(100, vintSelKensu) %>>100</option>
				</select>&nbsp;件
			</td>
        </tr>
	    <tr>
		    <td class="cell_header">
			    食材コード
		    </td>
		    <td class="cell_field" colspan="3">
			   <div style="width:150px;" class="left">
					<textarea name="txtShokuzaiSearchCode" id="txtShokuzaiSearchCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
					<input type="text" name="txtShokuzaiSearchCode_From" id="txtShokuzaiSearchCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
				</div>
				<div style="vertical-align: top;" class="left">
					&nbsp;～&nbsp;
					<input type="text" name="txtShokuzaiSearchCode_To" id="txtShokuzaiSearchCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
				</div>
				
				<input type="radio" value="<%= CON_MEISAI_SYOKUZAI_VALUE %>" 		name="rdoShokuzaiSearch" id="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_VALUE %>" checked	><label for="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_VALUE %>"		>値指定</label>
				<input type="radio" value="<%= CON_MEISAI_SYOKUZAI_VALUES %>" 	name="rdoShokuzaiSearch" id="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_VALUES %>" 		><label for="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_VALUES %>" 		>複数指定</label>
				<input type="radio" value="<%= CON_MEISAI_SYOKUZAI_FRONTMATCH %>" name="rdoShokuzaiSearch" id="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_FRONTMATCH %>" 	><label for="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_FRONTMATCH %>"	>前方一致</label>
				<input type="radio" value="<%= CON_MEISAI_SYOKUZAI_FANGE %>" 		name="rdoShokuzaiSearch" id="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_FANGE %>" 			><label for="rdoShokuzaiSearch_<%= CON_MEISAI_SYOKUZAI_FANGE %>" 		>範囲指定</label>
		    </td>
		</tr>
		<tr>
		    <td class="cell_header">
			    食材名称
		    </td>
		    <td class="cell_field" >
			    ＊&nbsp;<input type="text" id="txtShokuzaiNm" name="txtSyokuzaiNm" value="" maxlength="50" style="width:300;" />&nbsp;＊
		    </td>
		    <td class="cell_header">
			    規格
		    </td>
		    <td class="cell_field">
			    ＊&nbsp;<input type="text" id="txtKikaku" name="txtKikaku" value="" maxlength="10" style="width:100;" />&nbsp;＊
		    </td>
		</tr>
		<tr>
		    <td class="cell_header">
			    半製品区分
		    </td>
		    <td class="cell_field" colspan="3">
				<input type="radio" value="<%= CON_HANSEIHIN_KBN_ALL %>" name="rdoHanseihin" id="rdoHanseihin_<%= CON_HANSEIHIN_KBN_ALL %>" checked	><label for="rdoHanseihin_<%= CON_HANSEIHIN_KBN_ALL %>"		>全て</label>
				<input type="radio" value="<%= CON_HANSEIHIN_KBN_SHOKUZAI %>" name="rdoHanseihin" id="rdoHanseihin_<%= CON_HANSEIHIN_KBN_SHOKUZAI %>" 		><label for="rdoHanseihin_<%= CON_HANSEIHIN_KBN_SHOKUZAI %>" 		>食材のみ</label>
				<input type="radio" value="<%= CON_HANSEIHIN_KBN_HANSEIHIN %>" name="rdoHanseihin" id="rdoHanseihin_<%= CON_HANSEIHIN_KBN_HANSEIHIN %>" 	><label for="rdoHanseihin_<%= CON_HANSEIHIN_KBN_HANSEIHIN %>"	>半製品のみ</label>	    
		    </td>

		</tr>
		<tr>
		    <td class="cell_header">
			    発注仕入取扱食材
		    </td>
		    <td class="cell_field" colspan="3">
				<input type="radio" value="<%= CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU %>" name="rdoToriatsukaiShokuzai" id="rdoToriatsukaiShokuzai_<%= CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU %>" checked	><label for="rdoToriatsukaiShokuzai_<%= CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU %>"		>取扱中</label>
				<input type="radio" value="<%= CON_HACCHUU_SHIIRE_SHOKUZAI_ALL %>" name="rdoToriatsukaiShokuzai" id="rdoToriatsukaiShokuzai_<%= CON_HACCHUU_SHIIRE_SHOKUZAI_ALL %>" 		><label for="rdoToriatsukaiShokuzai_<%= CON_HACCHUU_SHIIRE_SHOKUZAI_ALL %>" 		>全て</label>
				<input type="radio" value="<%= CON_HACCHUU_SHIIRE_SHOKUZAI_SHUURYOU %>" name="rdoToriatsukaiShokuzai" id="rdoToriatsukaiShokuzai_<%= CON_HACCHUU_SHIIRE_SHOKUZAI_SHUURYOU %>" 	><label for="rdoToriatsukaiShokuzai_<%= CON_HACCHUU_SHIIRE_SHOKUZAI_SHUURYOU %>"	>取扱終了</label>			    
		    </td>
		</tr>
						
		<input type="hidden" id="idSearchShokuzaiCD_From" value="" />
		<input type="hidden" id="idSearchShokuzaiCD_To" value="" />
		<input type="hidden" id="idSearchShokuzaiKubun" value="" />
		<input type="hidden" id="idSearchShokuzaiName" value="" />
		<input type="hidden" id="idSearchShokuzaiKensu" value="" />
	</table>
	<label style="color: red;">※指定振替日時点で在庫棚卸用の取扱終了日が過ぎている食材は表示されません</label>
    <br>

	<%'コマンドボタン部%>
	<div id="idSyokuzaiSearchArea<% = xSecond %>_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="right">
				
			</td>
			<td width="50%" align="right">
			    <img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" class="img_button" name="SyokuzaiSearchClear" id="idSyokuzaiSearchArea<% = xSecond %>_btnClear" alt="クリア" />
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" class="img_button" name="SyokuzaiSearch" id="idSyokuzaiSearchArea<% = xSecond %>_btnSearch" alt="検索" />
			</td>
		</tr>
		</table>
	</div>
    <br>

	<div id="idSyokuzaiSearchLayerMeisai" style="margin-top: 10px;"></div>
	
	
</div>
<%
End Sub
%>

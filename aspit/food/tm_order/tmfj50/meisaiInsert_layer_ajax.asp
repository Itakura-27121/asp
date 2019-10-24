<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/const.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/default_html.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/meisaiInsert_layer_js.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/meisai_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisaiInsert_layer_ajax.asp
'*  機能概要    : 新規登録レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	Set apRequestDataMap = New RequestDataMap
	apstrLogName				= apRequestDataMap.GetStr("strLogName")
	apintResultCode	= G_CON_RESULT_CODE_SUCCESSFUL
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_MeisaiInsert_Layer()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
		Call asCreateHtml_MeisaiInsert_Layer()
	Case Else
		Call asCreateHtml_ResultMessage_Layer(MSG_ERR001)
	End Select
	Set apRequestDataMap = Nothing
	
Sub asMain_MeisaiInsert_Layer()
'************************************************************************
'*  関数名      : Sub asMain_MeisaiInsert_Layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------------
	' データ取得処理が何かあれば
	'--------------------------------------------------------
	'とりあえずエラー判定入れておく
	If apRequestDataMap.GetBool("blnIsError") Then
		apintResultCode	= G_CON_RESULT_CODE_NG
	End If
	
End Sub


Sub asCreateHtml_MeisaiInsert_Layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiInsert_Layer()
'*  機能概要    : 新規登録レイヤHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<form id="frmInsert" name="frmInsert">
<div id="idMessageBlock_Insert" class="nodisp" style="width:100%; padding: 10px 20px;">
	<div id="spanMessage_Insert" class="forMessage"></div>
</div>
<div id="divInsert">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="120px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'PrototypeCodeSecond')">
				コード
			</span>
		</td>
		<td class="cell_field" nowrap>
			<input type="text" id="lngPrototypeCode_Insert" class="txtAlphabet txtNum8" maxlength="8"
			 value="" />
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'PrototypeNameSecond')">
				名称
			</span>
		</td>
		<td class="cell_field" nowrap>
			<input type="text" id="strPrototypeName_Insert" class="txtName" maxlength="30"
			 value="" />
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			区分
		</td>
		<td class="cell_field" nowrap>
			<label for="intPrototypeKubun_Insert_<%=0%>">
				<input type="radio" name="intPrototypeKubun_Insert" id="intPrototypeKubun_Insert_<%=0%>" value="<%=0%>"
				 checked
				 />0
			</label>
			<label for="intPrototypeKubun_Insert_<%=1%>">
				<input type="radio" name="intPrototypeKubun_Insert" id="intPrototypeKubun_Insert_<%=1%>" value="<%=1%>"
				 />1
			</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			数量
		</td>
		<td class="cell_field" nowrap>
			<input type="text" id="lngPrototypeAmount_Insert" class="txtNum8" maxlength="8"
			 value="0" />
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			倍率
		</td>
		<td class="cell_field" nowrap>
			<input type="text" id="curPrototypeRate_Insert" class="txtNum8" maxlength="8"
			 value="1" />
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			ファイル名
		</td>
		<td class="cell_field" nowrap>
			<input type="text" id="strPrototypeFileName_Insert" style="width: 215px;" maxlength="100"
			 value="" />
		</td>
	</tr>
	<tr>
		<td class="cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki">
			企業
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="strKigyoCd_Insert" />
			<input type="hidden" class="LayerTop"  value="" />
			<input type="hidden" class="LayerLeft" value="350" />
		</td>
		<td class="cell_field" style="padding: 3px;" colspan="3">
			<select id="strKigyoCd_Insert" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" aspitignore="true" id="strKigyoCd_Insert_InitValue"     value="<% = 0 %>">
			<input type="hidden" aspitignore="true" id="strKigyoCd_Insert_FlagNoSelect"  value="1">
		</td>
	</tr>
	</table>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
		 alt="入力リセット" title="入力リセット" />
	</div>
	<div style="width: 100%">
		<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>" name="imgInsert_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
		 alt="登録" title="登録" />
	</div>
	※企業はレイヤ上で検索レイヤを表示するサンプルです
</div>
</form>
<%
	'JavaScriptを出力
	Call asCreateJavascriptHtml_MeisaiInsert_Layer()
End Sub
%>

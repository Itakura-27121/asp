<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tjf060/const.asp"-->
<!--#INCLUDE FILE="../tjf060/default_html.asp"-->
<!--#INCLUDE FILE="../tjf060/default_vbs.asp"-->
<!--#INCLUDE FILE="../tjf060/kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku_layer_ajax.asp
'*  機能概要    : レイヤヘッダーのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14. 3. 6 新規作成 by安田
'*              : Rev 16.5.27  No.16_007 ホンダ開発(#208)(CLng対応) by 藤本
'*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim xIdx
	Dim xMaxCount
	Dim aplngHaisouPattern '配送ﾊﾟﾀｰﾝCD
	Dim aplngKigyoCD
	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります

	apstrLogName     		= cfRequestToCStr("strLogName")
	aplngHaisouPattern    	= cfRequestToCLng("lngHaisouPattern",0)
	aplngKigyoCD			= cfRequestToCLng("lngKigyoCD",0)
	
	'--------------------------------------------------
	' Javascript読み込み
	'--------------------------------------------------
	Call asCreateJavascriptHtml_Layer2()

	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

	'--------------------------------------------------------
	' レイヤHTML
	'--------------------------------------------------------
	Call asCreateHtml_Kensaku_Layer()
		

Sub asCreateHtml_Kensaku_Layer()
'************************************************************************
'*  レイヤHTML
'************************************************************************
%>
<%
'--------------------------------------------------
' 検索条件表示部
'--------------------------------------------------
%>
<div id="divSyokuzaiSearch">
<form id="frmSyokuzaiSearch">
	<select id="idKigyoSelector2" name="selKigyo" class="sel_MeisaiTenpo" style="display:none;">	</select>
	<input type="hidden" id="idKigyoSelector2_InitValue"    value="<% = aplngKigyoCD%>">
	
	<table width="780px"  class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="common_search_cell_header cell_center" colspan="4">
				<font  style="vertical-align: middle;"  >検索条件</font>
				<img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" id="idMinimize" class="img_button" style="vertical-align: middle;position: relative; left: 330px;"  width="20px" height="20px" alt="検索条件の表示切替"/>
			</td>
		</tr>
	</table>
	
	<div id="divHedderOpenClose">
	<table width="780px"  class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="140px">
		<col width="240px">
		<col width="130px">
		<col width="270px">
	</colgroup>
		<tr>
			<td class="common_search_cell_header">
				表示件数
			</td>
			<td class="cell_left common_search_cell_field"  colspan="3">
				<select id="sel_MaxCount" name="sel_MaxCount" class="selNum3">
				<% For xIdx = 0 To UBound(aparrMaxCount) %>
					<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
				<% Next %>
				</select>
				件
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				大分類名
			</td>
			<td class="common_search_cell_field" style="padding: 3px;">
				<select id="idDaiBunruiSelector" name="selDaiBunruiList" style="width:240px">
				</select>
				<input type="hidden" id="idDaiBunruiSelector_FlagNoSelect"		value="2">
				<input type="hidden" id="idDaiBunruiSelector_IdKigyoSelect"		value="idKigyoSelector2">
			</td>			
			<td class="common_search_cell_header">
				中分類名
			</td>
			<td class="common_search_cell_field" style="padding: 3px;">
				<select id="idChuBunruiSelector" name="idChuBunruiList" style="width:240px">
				</select>
				<input type="hidden" id="idChuBunruiSelector_FlagNoSelect"		value="2">
				<input type="hidden" id="idChuBunruiSelector_IdKigyoSelect"		value="idKigyoSelector2">
				<input type="hidden" id="idChuBunruiSelector_IdDaiBunrui"		value="idDaiBunruiSelector">
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				食材コード
			</td>
			<td class="common_search_cell_field" colspan="3">
				<span style="width:150px;">
					<textarea name="txtSyokuzaiCode" id="txtSyokuzaiCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
					<input type="text" name="txtSyokuzaiCode_From" id="txtSyokuzaiCode_From" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
				</span>
				<span style="vertical-align: top;">
					&nbsp;～&nbsp;
					<input type="text" name="txtSyokuzaiCode_To" id="txtSyokuzaiCode_To" value="" maxlength="13" style="width:140px; ime-mode:disabled;">
				</span>
				<span  style="vertical-align: top;">
				<input type="radio" value="0" name="rdoShokuzai" id="rdoShokuzai_0"  style="vertical-align:middle;">
				<label for="rdoShokuzai_0">値指定</label>
				<input type="radio" value="1" name="rdoShokuzai" id="rdoShokuzai_1"  style="vertical-align:middle;">
				<label for="rdoShokuzai_1">複数指定</label>
				<input type="radio" value="2" name="rdoShokuzai" id="rdoShokuzai_2"  style="vertical-align:middle;">
				<label for="rdoShokuzai_2">前方一致</label>			
				<input type="radio" value="3" name="rdoShokuzai" id="rdoShokuzai_3"  style="vertical-align:middle;">
				<label for="rdoShokuzai_3">範囲指定</label>			
				</span>
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				食材名称
			</td>
			<td class="common_search_cell_field">
				＊&nbsp;<input type="text" id="txtSyokuzaiNm" name="txtSyokuzaiNm" value="" maxlength="50" style="width:200px;vertical-align:middle;" />&nbsp;＊
			</td>
			<td class="common_search_cell_header">
				規格
			</td>
			<td class="common_search_cell_field">
				＊&nbsp;<input type="text" name="txtKikaku" id="txtKikaku" value="" maxlength="20" style="width:220px;vertical-align:middle;">&nbsp;＊			
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				<!--span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'ToriatukaiSyokuzai')"-->
					取扱食材
				<!--/span-->
			</td>
			<td class="common_search_cell_field">
				<input type="radio" value="0" name="rdoToriatukaiSyokuzai" id="rdoToriatukaiSyokuzai_0" checked>
				<label for="rdoToriatukaiSyokuzai_0">取扱中</label>
				<input type="radio" value="1" name="rdoToriatukaiSyokuzai" id="rdoToriatukaiSyokuzai_1">
				<label for="rdoToriatukaiSyokuzai_1">全て</label>
				<input type="radio" value="2" name="rdoToriatukaiSyokuzai" id="rdoToriatukaiSyokuzai_2">
				<label for="rdoToriatukaiSyokuzai_2">取扱終了</label>			
			</td>
			<td class="common_search_cell_header">
				<!--span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HaisouPattern')"-->
					配送ﾊﾟﾀｰﾝ
				<!--/span-->
			</td>
			<td class="common_search_cell_field">
				<select id="idShiiresakiHaisouPatternSelectorLayer" name="selShiiresakiHaisouPattern_Layer" class="sel_100per">
				</select>
				<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_InitValue"     value="<% = aplngHaisouPattern %>">
				<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_FlagNoSelect"  value="2">
				<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_ValueType"     value="<% = 100 %>">
				<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_IdKigyoSelect"     value="idKigyoSelector2">
				<input type="hidden" id="idShiiresakiHaisouPatternSelectorLayer_SpecialValueType"     value="1">
			</td>
		</tr>
		<tr>
			<td class="common_search_cell_header">
				<!--span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'OrderBookTourokuJokyo')"-->
					ｵｰﾀﾞｰﾌﾞｯｸ登録状況
				<!--/span-->
			</td>
			<td class="common_search_cell_field" colspan="3">
				<input type="radio" value="0" name="rdoOrderBookTouroku" id="rdoOrderBookTouroku_0" checked>
				<label for="rdoOrderBookTouroku_0">全て</label>	
				<input type="radio" value="1" name="rdoOrderBookTouroku" id="rdoOrderBookTouroku_1">
				<label for="rdoOrderBookTouroku_1">登録済</label>
							
			</td>
		</tr>
	</table>
	</div>
	<br>
	<table width="780px">
		<tr>
			<td class="cell_right">
			<img class="img_button" name="imgSubClear"  alt="クリア"   src="<%= G_CON_IMG_BTN_SUB_CLEAR%>"  onclick="asjClearSubWin();">
			<img class="img_button" name="imgSubSearch"  alt="検索"   src="<%= G_CON_IMG_BTN_SUB_SEARCH%>">
			</td>
		</tr>
	</table>
</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message_Layer
%>
<div id="divLayerMessage1" class="forMessage" style="display:none;padding-left:200px;">
    <label style="font:bold 24px;">検索された食材がありません。</label><br /><br />
    <div style="float:left;">
    <img class="img_button CommandButton" name="imgCmdConfirm" id="imgCmdConfirm" alt="設定状況確認" title="設定状況確認"
        src="<% cwStr(G_CON_IMG_CMD_SETTEI_JYOKYO) %>">
    </div><br /><br /><br /><br /><label>にて設定状況をご確認ください。</label>
</div>
<br /><br />
<div id="divLayerMessage2" style="display:none;">
    <label style="font:bold;">可能性のある原因</label><br/>
    <label style="font:bold;">・食材の「取扱開始日」が作成したい伝票「納品日」より未来日付になっていませんか？</label><br/>
    ⇒取扱開始日以前の日付で伝票を起票することはできません。<br/>
    　業者食材一覧より取扱開始日の変更をしてください。<br/><br/>
    <label style="font:bold;">・食材の取扱が終了していませんか？</label><br/>
    ⇒取扱終了日の入力がある場合登録日付以降は発注も伝票起票もできません。<br/>
    　業者食材一覧より取扱終了日の変更する。<br/>
    　又は検索条件の「取扱条件」を「全て」に設定することで取扱終了した食材を含み検索することが可能です。<br/><br/>
    <label style="font:bold;">・食材が特定の店舗で利用不可になっていませんか？</label><br/>
    ⇒外食企業側の設定で業態、店舗ごとに利用制限をすることができます。<br/>
    　「食材設定状況確認」画面にて設定状況を確認後、外食企業へ変更依頼をしてください。<br/>
</div>


<!--明細ダミー-->
<div id="divDummyMeisaiLayer" style="height:auto; width:800px;">
</div>

<%
End Sub
%>
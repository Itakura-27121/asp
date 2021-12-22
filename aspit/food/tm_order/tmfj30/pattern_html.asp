<!-- pattern_html.asp -->
<%
Response.Charset = "Shift_JIS"

Const SQL_DEL_SUCCESS = -250


Sub asCreateHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern()
'*  機能概要    : 検索・明細情報を表示する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************

    Dim xIdx
    Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	xMaxCount = apintPattern_MaxCount
	xRcdNumber = aplngPattern_RcdNumber
	xRcdCount = apintPattern_RcdCount
	xSearchResult = apintPattern_SearchResult

%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<div id="divKensaku" class="divKensakuFrame">
	<table width="100%" class="tbl_shadow tbl_border tbl_border">
	<colgroup>
		<col width="100px">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_header">
			表示件数
		</td>
		<td class="cell_field">
			<select id="selPattern_SearchMaxCount" class="showNum">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>&nbsp;件
		</td>
	</tr>
	<tr>
	    <td class="cell_header">
		    仕入先コード
	    </td>
	    <td class="cell_field">
		    <div style="width:150px;" class="left">
		    	<textarea name="txtShiIreSakiCode" id="txtShiIreSakiCode" rows="3" style="display:none;width:140px; ime-mode:disabled;"></textarea>
		    	<input type="hidden" id="hidShiiresakiCodeTemp" />
			    <input type="text" name="txtShiIreSakiCode_From" id="txtShiIreSakiCode_From" value="" maxlength="8" style="width:140px; ime-mode:disabled;" />
		    </div>
			<div style="vertical-align: top;" class="left">
				&nbsp;～&nbsp;
				<input type="text" name="txtShiIreSakiCode_To" id="txtShiIreSakiCode_To" class="txtDisabled" value="" maxlength="8" disabled="disabled"  style="width:140px; ime-mode:disabled;" />
			</div>
			<input type="radio" value="1" name="rdoShiIreSaki" id="rdoShiIreSaki_1" checked="checked"><label for="rdoShiIreSaki_1">値指定</label>
			<input type="radio" value="2" name="rdoShiIreSaki" id="rdoShiIreSaki_2"><label for="rdoShiIreSaki_2">複数指定</label>
			<input type="radio" value="3" name="rdoShiIreSaki" id="rdoShiIreSaki_3"><label for="rdoShiIreSaki_3">前方一致</label>
			<input type="radio" value="4" name="rdoShiIreSaki" id="rdoShiIreSaki_4"><label for="rdoShiIreSaki_4">範囲指定</label>
	    </td>
	</tr>
	
	<tr>
		<td class="cell_header">
			仕入先名
		</td>
		<td class="cell_field">
			＊&nbsp;<input type="text" name="txtSName" id="txtSName" value="" maxlength="30" style="width:350px;"/>&nbsp;＊
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			設定
		</td>
		<td class="cell_field">
			<input type="radio" name="rdoKensaku" id="rdoKensaku_1" value="1" ><label for="rdoKensaku_1">設定済み</label>&nbsp;
			<input type="radio" name="rdoKensaku" id="rdoKensaku_2" value="2" ><label for="rdoKensaku_2">未設定</label>&nbsp;
			<input type="radio" name="rdoKensaku" id="rdoKensaku_3" value="3" checked="checked" ><label for="rdoKensaku_3">全て</label>
		</td>
	</tr>
	</table>
    <br />
	<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="" name="imgSeachDetailReset" alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button img_right">
    <br />
</div>
<br />

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<div id="divPatternMeisai">
</div>
<%
End Sub

Sub asCreateHtml_Pattern_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Pattern_Meisai()
'*  機能概要    : パターン設定画面のHTMLを出力する（明細部）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
	Dim xMaxCount			'データ表示件数
	Dim xRcdNumber			'データレコード位置
	Dim xRcdCount			'データ数
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	xMaxCount = apintPattern_MaxCount
	xRcdNumber = aplngPattern_RcdNumber
	xRcdCount = apintPattern_RcdCount
	xSearchResult = apintPattern_SearchResult
	
	' 現在ページ
	xPage = xRcdNumber/xMaxCount + 1
	' 総ページ数
	xPageMax = (xRcdCount + xMaxCount - 1) \ xMaxCount
	
	' ボタン表示制御
	If xPage > 1 Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xPage < xPageMax Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

%>

<%
'--------------------------------------------------
' 「次へ・前へ・件数」部
'--------------------------------------------------
 %>
<div id="divPatternPageButtons" style="width:850px;">
	<table style="width:100%;">
	<colgroup>
		<col width="80%">
		<col width="*">
	</colgroup>
	<tr>
		<td class="cell_center">
			<table style="width:70%;">
			<col width="10%">
			<col width="10%">
			<col />
			<col width="10%">
			<col width="10%">
			<tr>
		        <td class="cell_center">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPattern_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			         onclick="asPageMove_Pattern(this);" />
		        </td>
		        <td class="cell_center">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPattern_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			         onclick="asPageMove_Pattern(this);" />
		        </td>
		        <td class="cell_center" nowrap>
			        <select id="selPattern_Page" class="selNum4" onchange="asPageMove_Pattern(this);" style="vertical-align:middle;">
			        <%	For xIdx = 1 To xPageMax %>
				        <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			        <%	Next %>
			        </select>
			        /<% = xPageMax %>ページ&nbsp;&nbsp;（<% = xRcdCount %>件）
		        </td>
				<td class="cell_center">
			        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPattern_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			         onclick="asPageMove_Pattern(this);" />
		        </td>
				<td class="cell_center">
			        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPattern_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			         onclick="asPageMove_Pattern(this);" />
		        </td>
		    </tr>
		    </table>
		</td>

		<td class="cell_right">
			表示件数
			<select id="selPattern_MaxCount" class="showNumAjax" onchange="onChange_Pattern_MaxCount_With_Info(this.value);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(xMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
	</tr>
	</table>
	<input type="hidden" id="hidPattern_MaxCount"       value="<% = apintPattern_MaxCount %>" />
	<input type="hidden" id="hidPattern_RcdNumber"      value="<% = aplngPattern_RcdNumber %>" />
	<input type="hidden" id="hidPattern_PageMax"        value="<% = xPageMax %>" />

	<input type="hidden" id="hidPattern_DisNumber"      value="<% = apintPattern_DetailSearchArray(1) %>" />
	<input type="hidden" id="hidPattern_CodeStart"      value="<% = apintPattern_DetailSearchArray(2) %>" />
	<input type="hidden" id="hidPattern_CodeStop"       value="<% = apintPattern_DetailSearchArray(3) %>" />
	<input type="hidden" id="hidPattern_CodeKubun"      value="<% = apintPattern_DetailSearchArray(4) %>" />
	<input type="hidden" id="hidPattern_Name"           value="<% = apintPattern_DetailSearchArray(5) %>" />
	<input type="hidden" id="hidPattern_Conf"           value="<% = apintPattern_DetailSearchArray(6) %>" />
	<input type="hidden" id="hidCreateDateTime"         value="<% = apstrPattern_NowTime %>" />
</div>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divPatternMeisaiMain" class="divMeisaiMain">
	<table width="100%" class="tbl_shadow tbl_border">
	<colgroup>
		<col width="60px">
		<col width="500">
		<col width="40px">
	</colgroup>
    <tr>
	    <td class="cell_header cell_center">
		    仕入先コード
	    </td>
	    <td class="cell_header cell_center">
		    仕入先名
	    </td>
	    <td class="cell_header cell_center">
		    設定
	    </td>
    </tr>
	<%
	For xIdx = 0 To UBound(apstrPattern_ListTbl, 2)
	%>
	
	<% If apstrPattern_ListTbl(0, xIdx) = "0" Then %>
    <tr class="idShiIreSakiCode">
	    <td class="cell_field cell_left" bgcolor='<% if apstrPattern_ListTbl(2, xIdx) = "2" then Response.Write("background-color:#bbbbbb;")  %>' colspan="2">    
		    <a onclick="return false;" style="text-decoration:underline; cursor:pointer; color:Blue;"><% = apstrPattern_ListTbl(1, xIdx) %></a>
		    <!--<input type="hidden" id="hidPatternMain_Code_<% = xIdx %>" value="<% = apstrPattern_ListTbl(0, xIdx) %>" />-->
	    </td>

	    <td class="cell_field cell_center" bgcolor='<% if apstrPattern_ListTbl(2, xIdx) = "2" then Response.Write("background-color:#bbbbbb;")  %>'>
		    <% if apstrPattern_ListTbl(2, xIdx) = "2" then Response.Write("有")  %>
	    </td>
	    <input type="hidden" name="sCode" value="<% = apstrPattern_ListTbl(0, xIdx) %>" />
	    <input type="hidden" name="sName" value="<% = apstrPattern_ListTbl(1, xIdx) %>" />
	    <input type="hidden" name="sConf" value="<% = apstrPattern_ListTbl(2, xIdx) %>" />
    </tr>
    <% Else %>
    <tr class="idShiIreSakiCode">
	    <td class="cell_field cell_right" style='<% if apstrPattern_ListTbl(2, xIdx) = "2" then Response.Write("background:#bbbbbb;")  %>  color:Blue;'>    
		    <a onclick="return false;" style="text-decoration:underline; cursor:pointer;"><% = apstrPattern_ListTbl(0, xIdx) %></a>
		    <!--<input type="hidden" id="hidPatternMain_Code_<% = xIdx %>" value="<% = apstrPattern_ListTbl(0, xIdx) %>" />-->
	    </td>
	    <td class="cell_field cell_left" style='<% if apstrPattern_ListTbl(2, xIdx) = "2" then Response.Write("background:#bbbbbb;")  %>  color:Blue;'>
		    <a onclick="return false;" style="text-decoration:underline; cursor:pointer;"><% = apstrPattern_ListTbl(1, xIdx) %></a>
	    </td>
	    <td class="cell_field cell_center" style='<% if apstrPattern_ListTbl(2, xIdx) = "2" then Response.Write("background:#bbbbbb;")  %>'>
		    <% if apstrPattern_ListTbl(2, xIdx) = "2" then Response.Write("有")  %>
	    </td>
	    <input type="hidden" name="sCode" value="<% = apstrPattern_ListTbl(0, xIdx) %>" />
	    <input type="hidden" name="sName" value="<% = apstrPattern_ListTbl(1, xIdx) %>" />
	    <input type="hidden" name="sConf" value="<% = apstrPattern_ListTbl(2, xIdx) %>" />
    </tr>
    <% End If %>
	<%
	Next
	%>
	</table>
</div>
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idMeisaiTestLayer" class="PopupWrapper" style="width: 800px;">
	
	<div class="divTitleBox1 divTitleBox1Red">
		<div class="divTitleBox2 divTitleBox2Red">
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser" name="tmfj30LayerClose">
			<div class="divTitleBox3">食材登録ルールマスタ（設定）</div>
		</div>
	</div>
	<div id="idMeisaiTestLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%
	'Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("txtShokuDaiBunruiShokiValue", true)
	'Call csIncludeShokuzaiChuBunruiSelectHeader_Param("txtShokuChuBunruiShokiValue", true)
End Sub
%>

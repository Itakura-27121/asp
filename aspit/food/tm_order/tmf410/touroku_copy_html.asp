<!-- TourokuCopy_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_TourokuCopy()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TourokuCopy()
'*  機能概要    : 複写登録画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>

<%
'--------------------------------------------------
' 複写ステップ表示部
'--------------------------------------------------
%>
<br>
<div id="divTourokuCopyStep" style="width:1000px;">
<table>
    <tr>
        <td>
            <img class="img_nodisp" name="imgStep1_off" alt="ステップ1：複写先検索"  src="<% = G_CON_IMG_ICON_COPY_STEP1_OFF %>">
            <img class="img_nodisp" name="imgStep1_on" alt="ステップ1：複写先検索"  src="<% = G_CON_IMG_ICON_COPY_STEP1_ON %>">
        </td>
        <td>
            <img class="img_nodisp" name="imgStep2_off" alt="ステップ2：複写先選択"  src="<% = G_CON_IMG_ICON_COPY_STEP2_OFF %>">
            <img class="img_nodisp" name="imgStep2_on" alt="ステップ2：複写先選択"  src="<% = G_CON_IMG_ICON_COPY_STEP2_ON %>">
        </td>
        <td>
            <img class="img_nodisp" name="imgStep3_off" alt="ステップ3：複写登録"  src="<% = G_CON_IMG_ICON_COPY_STEP3_OFF %>">
            <img class="img_nodisp" name="imgStep3_on" alt="ステップ3：複写登録"  src="<% = G_CON_IMG_ICON_COPY_STEP3_ON %>">
        </td>
        <td style="width:100px;">
        </td>
        <td >
            <img class="img_button img_nodisp" name="img_StepPrev" alt="前のステップへ戻る"  src="<% = G_CON_IMG_BTN_STEP_PREV %>">
        </td>
    </tr>
</table>
<br />
<span id = "CopyExplanation_Kensaku" class="forMessage" >※検索実行してステップ２へ</span>
<span id = "CopyExplanation_Kakunin" class="forMessage" style = "display:none;">※下記一覧より複写先の対象をチェックし、画面右上の確認ボタンを押してステップ３へ</span>
<span id = "CopyExplanation_Koushin" class="forMessage" style = "display:none;">
    ※更新を行うと、「複写元」の設定情報を「複写先」に反映します。<br>
    複写により、複写先で個別設定済みのデータは複写元の設定で上書きされます。ご注意ください。
</span>
</div>
<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
    Call asCreateHtml_Common_Message
%>

<%
'--------------------------------------------------
' 複写元情報表示部
'--------------------------------------------------
%>
<br>
<div id="divTourokuCopySource">
<%
    Call asCreateHtml_TourokuCopy_Source()
%>
</div>
<%
'--------------------------------------------------
' 複写先検索部
'--------------------------------------------------
%>
<br>
<div id="divTourokuCopySearchFrame" style="width:800px;">
<%
    Call asCreateHtml_TourokuCopy_SearchJoken()
%>
</div>
<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>

<div id="divArrow" style = "display:none;">
<table>
    <tr>
        <td>
            <img  name="imgArrow" alt="矢印"  src="<% = G_CON_IMG_ICON_ARROW %>">
        </td>
    </tr>
</table>
</div>
<br>
<div id = "divTourokuCopyResult">
</div>
<div id="divTourokuCopyMeisai">
</div>
<br>
<div id="divTourokuCopyKakunin">
</div>
<%

'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<%'オーダーブックメンテナンス仕入先設定用レイヤー %>
<div id="idSetteiLayer_CopyTouroku" class="PopupWrapper LayerFrame" style="width: 800px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<br>
	<div class = "common_search_div_title" width ="80%">
	    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    <div id = "SetteiLayer_Title" class="divTitleBox3" style="float: left;">オーダーブックメンテナンス権限 &nbsp; 仕入先設定</div>
	</div>
	<div id="idSetteiLayerDefault" style="margin-top: 10px;">
	</div>
	<div id="idSetteiLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%'仕入先別設定用レイヤー %>
<div id="idSetteiLayer_CopySiire" class="PopupWrapper LayerFrame" style="width: 550px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<br>
	<div class = "common_search_div_title" width ="80%">
	    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    <div id = "SetteiLayer_Title" class="divTitleBox3" style="float: left;">表示制御&nbsp;仕入先別設定</div>
	</div>
	<div id="idSiireSetteiLayerDefault" style="margin-top: 10px;">
	</div>
	<div id="idSiireSetteiLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%'部門別設定用レイヤー %>
<div id="idSetteiLayer_CopyBumon" class="PopupWrapper LayerFrame" style="width: 550px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
	<br>
	<div class = "common_search_div_title" width ="80%">
	    <div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
	    <div id = "SetteiLayer_Title" class="divTitleBox3" style="float: left;">表示制御&nbsp;部門別設定</div>
	</div>
	<div id="idBumonSetteiLayerDefault" style="margin-top: 10px;">
	</div>
	<div id="idBumonSetteiLayerMeisai" style="margin-top: 10px;">
	</div>
</div>
<%    
    '店舗検索レイヤー
    Call csCreateTenpoSearchLayerHtml_Param(False)  '初期表示画面用

End Sub

Sub asCreateHtml_TourokuCopy_Source()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TourokuCopy_Source()
'*  機能概要    : 複写登録画面・複写元情報のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
    Dim xHBTanniLbl
    Dim xStartDayLbl
    Dim xEndDayLbl
    Dim xSiyouGyomuKbnLbl
    Dim xOB_TenpoLbl
    Dim xColspan_Basic      '基本設定ヘッダーの列幅
    Dim xColspan_OBCtrl     'OBﾒﾝﾃ設定ヘッダーの列幅
    Dim xColCount           '表示制御設定のセルサイズ
    
    '--発注分類単位
    If apintHacchuBunruiTanni = P_CON_HB_TANNI_GYOTAI Then
        xHBTanniLbl = "業態"
    Else
        xHBTanniLbl = "店舗"
    End If
    
    '--使用開始日
    If apstrUseStartDay = "0000/00/00" Then
        xStartDayLbl = ""
    Else
        xStartDayLbl = Left(apstrUseStartDay,4) & "年" & Mid(apstrUseStartDay,6,2) & "月" & Right(apstrUseStartDay,2) & "日"
    End If
    '--使用終了日
    If apstrUseEndDay = "9999/99/99" Then
        xEndDayLbl = ""
    Else
        xEndDayLbl = Left(apstrUseEndDay,4) & "年" & Mid(apstrUseEndDay,6,2) & "月" & Right(apstrUseEndDay,2) & "日"
    End If 
    
    '--使用業務区分
    Select Case apintShiyouGyomuKbn
    Case P_CON_GYOMU_ZAIKO_HACCHU
        xSiyouGyomuKbnLbl = "両方で使用"
    Case P_CON_GYOMU_HACCHU_ONLY
        xSiyouGyomuKbnLbl = "発注でのみ使用"
    Case P_CON_GYOMU_ZAIKO_ONLY
        xSiyouGyomuKbnLbl = "在庫・棚卸で使用"
    End Select
    
    
    '--OBメンテナンス・店舗設定
    Select Case apOBMaintenance_TenpoFlg
    Case P_CON_OB_TENPO_ADD_DELETE
        xOB_TenpoLbl = "追加・削除可"
    Case P_CON_OB_TENPO_DELETE_ONLY
        xOB_TenpoLbl = "削除のみ可"
    Case P_CON_OB_TENPO_UNAVAILABLE
        xOB_TenpoLbl = "全て不可"
    End Select
    
    '--列幅の設定
    '---基本設定ヘッダー
    If apstrwkComType = CON_HONBU Then
        xColspan_Basic = 4
    Else
        xColspan_Basic = 2
    End If
    '---OBﾒﾝﾃ設定ヘッダー
    If apOBMaintenance_ShiireFlg = P_CON_SETTEI_EXIST and apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then
        xColspan_OBCtrl = 2
    Else
        xColspan_OBCtrl = 1
    End If    
%>

<table class="tbl_radius tbl_shadow tbl_border" style="width:300px;">
<tr>
    <td class = "cell_header2 cell_center">◆複写元</td>
</tr>
</table>

<br>
<table class="tbl_radius tbl_shadow tbl_border" style="width:1200px;">
<colgroup>
    <%'※本部ログイン時
    If apstrwkComType = CON_HONBU Then %>
        <col width="120">
        <col width="200">
    <%End If %>
    <col width="100">
    <col width="200">
    <col width="120">
    <col width="120">
    <col width="120">
    <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合 %>
    <% If apintHBDispFlg_Shiiresaki = 1 Then %>
    <col width="120">
    <% End If %>
    <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合 %>
    <% If apintHBDispFlg_Bumon = 1 Then %>
    <col width="120">
    <% End If %>
    <%If apOBMaintenance_ShiireFlg = P_CON_SETTEI_EXIST and apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then 
    'OBメンテナンス仕入先設定がある かつ 店舗発注分類の場合%>
        <col width="110">
        <col width="110">
    <%ElseIf apOBMaintenance_ShiireFlg = P_CON_SETTEI_EXIST or apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then 
    'OBメンテナンス仕入先設定がある または 店舗発注分類の場合%>
        <col width="220">
    <%End If %>    
</colgroup>
<tr>
    <td colspan = "<%=xColspan_Basic %>" class="search_cell_group_header cell_center">基本設定</td>
    <td colspan = "2" class="search_cell_group_header cell_center">
		使用期間設定
	</td>
		
	<% xColCount = 1
	    'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合
	    If apintHBDispFlg_Shiiresaki = 1 Then xColCount = xColCount +1
	    
	    'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合
	    If apintHBDispFlg_Bumon = 1 Then xColCount = xColCount +1
	%>	
    <td colspan = "<%=xColCount %>" class="search_cell_group_header cell_center">
		表示制御設定
    </td>
	<%If apOBMaintenance_ShiireFlg = P_CON_SETTEI_EXIST or apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then 'OBメンテナンス仕入先設定があるか店舗発注分類の場合のみ表示%>
	    <td  colspan = "<%=xColspan_OBCtrl %>" class="search_cell_group_header cell_center">
	        オーダーブックメンテナンス権限設定
	    </td>
	<%End If %>
</tr>
 <tr>
<%'※本部ログイン時
If apstrwkComType = CON_HONBU Then %>
	<td class="cell_header2 cell_center" nowrap>
	    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiTanni')">
	    発注分類設定単位
	    </span>
	</td>
	 <td class="cell_header2 cell_center" nowrap>
	    <%=xHBTanniLbl%>名称
    </td>
<%End If %>
    <td class="cell_header2 cell_center" nowrap>
		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiCD')">
		発注分類コード
		</span>
	</td>
	<td class="cell_header2 cell_center" nowrap>
		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiNM')">
		発注分類名称
		</span>
	</td>
	<td class="cell_header2 cell_center" nowrap>
    	<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiStartDay')">
    	使用開始日
    	</span>
    <td class="cell_header2 cell_center" nowrap>
    	<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiEndDay')">
    	使用終了日
    	</span>
    </td>
    <td class="cell_header2 cell_center" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiGyomuKbn')">
        使用業務区分
        </span>
    </td>
    <%'--Rev 14/6/6------------------------------------------ %>
    <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
    <% If apintHBDispFlg_Shiiresaki = 1 Then %>
        <td class="cell_header2 cell_center" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiDispCtrl_Shiire')">
            仕入先別設定
            </span>
        </td>
    <% End If %>
    <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
    <% If apintHBDispFlg_Bumon = 1 Then %>
        <td class="cell_header2 cell_center" nowrap>
            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this,'HacchuBunruiDispCtrl_Bumon')">
            部門別設定
            </span>
        </td>
    <% End If %>
    <%'----------------------------------------------------- %>
    <%If apOBMaintenance_ShiireFlg = P_CON_SETTEI_EXIST Then 'OBメンテナンス仕入先設定がある場合のみ表示%> 
    <td class="cell_header2 cell_center" nowrap>
        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBCtrl_Shiire')">
        仕入先設定
        </span>
    </td>
    <%End If %>
    <%If apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then '店舗発注分類の場合のみ表示%>
        <td class="cell_header2 cell_center" nowrap>
		    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'OBCtrl_Tenpo')">
		    店舗設定
		    </span>
	    </td>
	<%End If %>  
</tr>
<tr>
<%'※本部ログイン時
If apstrwkComType = CON_HONBU Then %>
    <td class="sub_cell_field cell_center">
	    <%=xHBTanniLbl %>
	</td>
    <td  class="sub_cell_field cell_left" >      
        <%=apstrColumnNM %>
    </td>
<%End If %>
	<td class="sub_cell_field cell_right">
	    <%=apintHacchuBunruiCD %>
	</td>
	<td class="sub_cell_field cell_left" name="HacchuNm_From" style="background-color:LightSkyBlue" >
	    <%=apstrHacchuBunruiNM %>
	</td>
	<td class="sub_cell_field cell_center" name="UseTime_From" style="background-color:LightSkyBlue" >
        <%=xStartDayLbl %>
    </td>
    <td class="sub_cell_field cell_center" name="UseTime_From" style="background-color:LightSkyBlue" >
        <%=xEndDayLbl %>
    </td>
    <td class="sub_cell_field cell_center" name="Gyomu_From" style="background-color:LightSkyBlue" >
        <%=xSiyouGyomuKbnLbl %>
    </td>  
    <%'--Rev 14/6/6------------------------------------------ %>
    <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_仕入先 = 1 の場合表示 %>
    <% If apintHBDispFlg_Shiiresaki = 1 Then %>
        <td class="sub_cell_field cell_center" name="Disp_From" style="background-color:LightSkyBlue" >
            <% If apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND apExist_SiireFlg = 1 Then %>
            <%'店舗発注分類かつ設定がある場合表示 %>
                <img class="img_button center" name="imgSiireSettingLayer" alt="設定表示" src="<%= G_CON_IMG_BTN_SUB_DISPSETTEI%>">
            <% End If %>
        </td>
    <% End If %>
    <%'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門 = 1 の場合表示 %>
    <% If apintHBDispFlg_Bumon = 1 Then %>
        <td class="sub_cell_field cell_center" name="Disp_From" style="background-color:LightSkyBlue" >
            <% If apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO AND apExist_BumonFlg = 1 Then %>
            <%'店舗発注分類かつ設定がある場合表示 %>
                <img class="img_button center" name="imgBumonSettingLayer" alt="設定表示" src="<%= G_CON_IMG_BTN_SUB_DISPSETTEI%>">
            <% End If %>  
        </td>   
    <% End If %>
    <%'----------------------------------------------------- %>
    <%If apOBMaintenance_ShiireFlg = P_CON_SETTEI_EXIST Then 'OBメンテナンス仕入先設定がある場合のみ表示%>    
    <td class="sub_cell_field cell_center" name="OBMenteSiire_From" style="background-color:LightSkyBlue" >
        <% If apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then %>
        <img class="img_button center" name="imgCmdSettei_OBCtrl_Shiire" alt="設定表示" src="<%= G_CON_IMG_BTN_SUB_DISPSETTEI%>">
        <% End If %>
    </td>    
    <%End If %>
    <%If apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then '店舗発注分類の場合のみ表示%>
        <td class="sub_cell_field cell_center" name="OBMenteTenpo_From" style="background-color:LightSkyBlue" >
	        <%=xOB_TenpoLbl %>
	    </td>
	<%End If %>
</tr>
</table>
<br />
<label style="background-color:LightSkyBlue">&nbsp;&nbsp;&nbsp&nbsp;&nbsp;&nbsp;&nbsp&nbsp;&nbsp;&nbsp;&nbsp&nbsp;</label>
<font style="color:Red"><b>・・・複写対象となる項目です。本項目以外は複写対象とはなりません。</b></font>

<!--複写登録時用複写元データ-->
<input type="hidden" id="hidDefaultTourokuMode" name="hidDefaultTourokuMode" value="<%= apintTourokuMode %>"><!--画面遷移前の登録モード-->
<input type="hidden" id="hidDefaultWkCreateTime" name="hidDefaultWkCreateTime" value="<%= apstrWkCreateTime %>">
<input type="hidden" id="hidCopySourceHBTanni" name="hidCopySourceHBTanni" value="<%= apintHacchuBunruiTanni %>">
<input type="hidden" id="hidCopySourcecolumnCD" name="hidCopySourcecolumnCD" value="<%= apintColumnCD %>">
<input type="hidden" id="hidCopySourceHBCode" name="hidCopySourceHBCode" value="<%= apintHacchuBunruiCD %>">
<input type="hidden" id="hidCopySourceHBName" name="hidCopySourceHBName" value="<%= apstrHacchuBunruiNM %>">
<input type="hidden" id="hidCopySourceUseStartDay" name="hidCopySourceUseStartDay" value="<%= apstrUseStartDay %>">
<input type="hidden" id="hidCopySourceUseEndDay" name="hidCopySourceUseEndDay" value="<%= apstrUseEndDay %>">
<input type="hidden" id="hidCopySourceShiyouGyomuKbn" name="hidCopySourceShiyouGyomuKbn" value="<%= apintShiyouGyomuKbn %>">
<input type="hidden" id="hidCopySourceOBShiireFlg" name="hidCopySourceOBShiireFlg" value="<%= apOBMaintenance_ShiireFlg %>">
<input type="hidden" id="hidCopySourceOBTenpo" name="hidCopySourceOBTenpo" value="<%= apOBMaintenance_TenpoFlg %>">
<input type="hidden" id="hidCopySourceHBDisp_ShiireFlg" name="hidCopySourceHBDisp_ShiireFlg" value="<%= apHBDispFlg_Shiiresaki %>">
<%
End Sub

Sub asCreateHtml_TourokuCopy_SearchJoken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TourokuCopy_SearchJoken()
'*  機能概要    : 複写登録画面・複写先検索条件のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by 森川
'************************************************************************
Dim xIdx
%>
<br>
<table class="tbl_radius tbl_shadow tbl_border" style="width:300px;">
<tr>
    <td class = "cell_header2 cell_center">◆複写先検索</td>
</tr>
</table>

<br>
<form method="POST" name="frmSearch" onsubmit="return false" target="_self">
<table class="tbl_radius tbl_shadow tbl_border" style="width:800px;">
<tr>
	<td colspan = "2" class = "search_cell_group_header cell_center" nowrap>表示条件</td>
</tr>
<tr>
	<td width="150px" class="cell_header2" nowrap>
		表示件数
	</td>
	<td class="cell_left cell_field">
		<select id="sel_MaxCount" name="sel_MaxCount" class="selNum4">
		<% For xIdx = 0 To UBound(aparrMaxCount) %>
			<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
		<% Next %>
		</select>
		&nbsp;件
	</td>
</tr>
<%If apstrWkComType <> CON_HONBU Then  %>
	<tr>
	    <td colspan = "2" class = "search_cell_group_header cell_center" nowrap>絞込条件</td>
	</tr>
	<tr>
	    <td width="150px" class="cell_header2" nowrap>
			    登録状況
		</td>
		<td class="cell_left cell_field">
			<input type="checkbox" name="chkCopyTouroku_Shinki" id="chkCopyTouroku_Shinki" value="1"  checked>
			 <label for ="chkCopyTouroku_Shinki"> 新規登録</label>
			 <input type="checkbox" name="chkCopyTouroku_Koushin" id="chkCopyTouroku_Koushin" value="1" >
			 <label for ="chkCopyTouroku_Koushin">&nbsp; 既存の発注分類に上書き</label>
		</td>
	</tr>
<%End If %>
</table>
<%If apstrWkComType = CON_HONBU Then    '本部ログイン時 %>
	<table class="tbl_radius tbl_shadow tbl_border" style="width:800px;">
	    <tr>
		    <td width="150px" class="cell_header2" nowrap>
			    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiTanni')">
			    発注分類設定単位
			    </span>
		    </td>
		    <td colspan="3" class="cell_field" nowrap>
			    <input type="radio" name="rdoHacchuBunruiTanni" id="rdoHacchuBunruiTanni_0" class = "HacchuBunruiTanni" value="0" <% = cfCompareToChecked(apintDefaultHBTanni, 0) %> >
			    <label for="rdoHacchuBunruiTanni_0">業態</label>
			    <input type="radio" name="rdoHacchuBunruiTanni" id="rdoHacchuBunruiTanni_1" class = "HacchuBunruiTanni" value="1" <% = cfCompareToChecked(apintDefaultHBTanni, 1) %>>
			    <label for="rdoHacchuBunruiTanni_1">店舗</label>
		    </td>
	    </tr>
	    <tr>
            <td colspan = "4" class = "search_cell_group_header cell_center" nowrap>絞込条件</td>
        </tr>
        <tr>
	        <td width="150px" class="cell_header2" nowrap>
			        登録状況
		    </td>
		    <td colspan = "3" class="cell_left cell_field">
		        <input type="checkbox" name="chkCopyTouroku_Shinki" id="chkCopyTouroku_Shinki" value="1"  checked>
			    <label for ="chkCopyTouroku_Shinki"> 新規登録</label>
			    <input type="checkbox" name="chkCopyTouroku_Koushin" id="chkCopyTouroku_Koushin" value="1" >
			    <label for ="chkCopyTouroku_Koushin">&nbsp; 既存の発注分類に上書き</label>
		    </td>
	    </tr>
		<tr>
		    <td width="150px" class="cell_header2" nowrap>
		    	業態名
		   	</td>
	   		<td id = "Td_GyotaiSelect" width="250px"  class="cell_field" style="padding: 3px;">
		        <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size = "5" multiple>
		        </select>
		        <input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = 0 %>">
		        <input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
		        <input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>">
	        </td>
	        <td width="150px" class="Class_TenpoSelect cell_header_search TenpoSearchAreaOpener" nowrap>
				店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
				<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
				<input type="hidden" class="LayerTop" value="" />
				<input type="hidden" class="LayerLeft" value="350" />
			</td>
			<td width="250px" class="Class_TenpoSelect cell_field" style="padding: 3px;">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size = "5" multiple>
				</select>
				<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = 0 %>">
				<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="1">
				<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			</td>
		</tr>	   	
    </table>
<%End If %>
<table class="tbl_radius tbl_shadow tbl_border" style="width:800px;">
	<tr>
		<td rowspan = "2" width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiShiyouKikan')">
			使用期間
			</span>
		</td>
		<td class="cell_field" nowrap>
			<%Call asSet_ShiyouKikan 	'使用期間表示HTML%>
		</td>
	</tr>
	<tr>
		<td class="cell_field" nowrap>
			<input type="checkbox" name="chkUse_End" id="chkUse_End" value="1" <% = cfCompareToChecked(apintUseEnd, 1) %>>
			<label for ="chkUse_End"><span class = "Shiteibi_Lbl"></span>&nbsp; 時点で使用終了</label>
			<input type="checkbox" name="chkUse_Now" id="chkUse_Now" value="1"<% = cfCompareToChecked(apintUseNow, 1) %> >
			<label for ="chkUse_Now"><span class = "Shiteibi_Lbl"></span>&nbsp; 時点で使用中</label>
			<input type="checkbox" name="chkUse_Before" id="chkUse_Before"  value="1" <% = cfCompareToChecked(apintUseBefore, 1) %>>
			<label for ="chkUse_Before"><span class = "Shiteibi_Lbl"></span>&nbsp; 時点で使用開始前</label>
		</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiGyomuKbn')">
			使用業務区分
			</span>
		</td>
		<td class="cell_field" nowrap>
			<input type="checkbox" name="chkUse_ZaikoHacchu" id="chkUse_ZaikoHacchu" value="1" <% = cfCompareToChecked(apintUseZaikoHacchu, 1) %> >
			<label for="chkUse_ZaikoHacchu">在庫・発注で使用</label>
			<input type="checkbox" name="chkUse_HacchuOnly" id="chkUse_HacchuOnly" value="1" <% = cfCompareToChecked(apintUseHacchuOnly, 1) %>>
			<label for="chkUse_HacchuOnly">発注でのみ使用</label>
			<input type="checkbox" name="chkUse_ZaikoOnly" id="chkUse_ZaikoOnly" value="1" <% = cfCompareToChecked(apintUseZaikoOnly, 1) %> >
			<label for="chkUse_ZaikoOnly">在庫でのみ使用</label>
		</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiCD')">
			発注分類コード
			</span>
		</td>
		<td class="cell_field" nowrap>
		    <div style="width:63px;" class="left">
		        <textarea name="txtHacchuBunruiCD" id="idtxtHacchuBunruiCD" style="width:55px; text-align: right; ime-mode: disabled; display: none;" rows = "3"></textarea>
			    <input type="text" name="txtHacchuBunruiCD_F" id="idtxtHacchuBunruiCD_F" class="txtNum7" style="text-align: right;" maxlength="4">
			</div>
			<div style="vertical-align: top;" class="left">
			    &nbsp;～&nbsp;
			    <input type="text" name="txtHacchuBunruiCD_T" id="idtxtHacchuBunruiCD_T" class=" txtNum7" style="text-align: right;" maxlength="4">
			    &nbsp;&nbsp;
			</div>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_0" class="rdo_HB_CDShitei" value="0"  checked>
			<label for="rdoHBShitei_0">値指定</label>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_1" class="rdo_HB_CDShitei" value="1" >
			<label for="rdoHBShitei_1">複数指定</label>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_2" class="rdo_HB_CDShitei" value="2" >
			<label for="rdoHBShitei_2">前方一致</label>
			<input type="radio" name="rdoHBShitei" id="rdoHBShitei_3" class="rdo_HB_CDShitei" value="3" >
			<label for="rdoHBShitei_3">範囲指定</label>
		</td>
	</tr>
	<tr>
		<td width="150px" class="cell_header2" nowrap>
			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HacchuBunruiNM')">
			発注分類名称
			</span>
		</td>
		<td class="cell_field" nowrap>
			＊
			<input type="text" name="txtHacchuBunruiNM" id="idtxtHacchuBunruiNM"  style=" width: 250px;" maxlength=20">
			＊
		</td>
	</tr>
	<tr>
	    <td colspan = "2" class = "search_cell_group_header cell_center" nowrap>複写対象</td>
	</tr>
	<tr>
	    <td class="cell_header2" style="height:40px; width:150px;" nowrap>
			複写対象
		</td>
		<td  class="cell_field" style="height:40px;" nowrap>
			<input type="checkbox" name="chkCopy_Name" id="chkCopy_Name" value="1" checked onchange="asColorChange(this.id)">
			<label for ="chkCopy_Name">発注分類名称 </label>
			<input type="checkbox" name="chkCopy_Kikan" id="chkCopy_Kikan" value="1" checked onchange="asColorChange(this.id)">
			<label for ="chkCopy_Kikan">使用期間</label>
			<input type="checkbox" name="chkCopy_GyomuKbn" id="chkCopy_GyomuKbn"  value="1" checked onchange="asColorChange(this.id)">
			<label for ="chkCopy_GyomuKbn">使用業務区分</label>
			<%'Rev 14/6/6 %>
			<% If (apintHBDispFlg_Shiiresaki = 1 OR apintHBDispFlg_Bumon = 1) AND apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then %>
			    <input class = "Class_TenpoSelect" type="checkbox" name="chkCopy_DispCtrl" id="chkCopy_DispCtrl" value="1" checked onchange="asColorChange(this.id)">
			    <label class = "Class_TenpoSelect" for ="chkCopy_DispCtrl">表示制御設定</label>
			<% End If %>
			<br />
			<%If apOB_Shiire_CopyFlg = 1 AND apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then %>
			    <input class = "Class_TenpoSelect" type="checkbox" name="chkCopy_OBCtrlShiire" id="chkCopy_OBCtrlShiire" value="1" checked onchange="asColorChange(this.id)">
			    <label class = "Class_TenpoSelect" for ="chkCopy_OBCtrlShiire">オーダーブックメンテナンス権限（仕入先） </label>
			<%End If %>
			<%If apstrWkComType = CON_HONBU And apintHacchuBunruiTanni = P_CON_HB_TANNI_TENPO Then%>
			    <input class = "Class_TenpoSelect" type="checkbox" name="chkCopy_OBCtrlTenpo" id="chkCopy_OBCtrlTenpo" value="1" checked onchange="asColorChange(this.id)">
			    <label class = "Class_TenpoSelect" for ="chkCopy_OBCtrlTenpo">オーダーブックメンテナンス権限（店舗）</label>
			<%End If%>			
		</td>
	</tr>
	
	</table>
	<br>
	<%'Rev 14/6/6 %>
	<table style="width:800px;">
	<tr>
	    <td>
	        <font style="color:Red"><b>※オーダーブックメンテナンスと表示制御設定の複写は<br />
	        &nbsp;&nbsp;&nbsp;&nbsp;複写元、および複写先の発注分類設定単位が店舗の場合可能となります
	        </b></font>
	    </td>
	    <td>
	        <%'リセットボタン%>
	        <img src="<%= G_CON_IMG_BTN_SUB_RESET%>" alt="入力リセット" name="imgReset" class="img_right img_button">
	    </td>
	</tr>
	</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<!--発注分類CD入力チェック用hideen項目-->
	<input type="hidden" id="hidHBCodeMulti" >
	</form>

<%
End Sub
%>

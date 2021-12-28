<!-- download_html.asp -->

<%
'************************************************************************
'*  ファイル名  : download_html.asp
'*  機能概要    : ダウンロード時初期表示処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>

<%
Sub asCreateHtml_Download()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Download
'*  機能概要    : ダウンロード実行画面のHTML出力
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	
	'戻るボタンクリック時サブミットフォーム
	Call asMake_BackHiddenFormHtml()
	
	If apblnIsError Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If


%>
<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">
<div style="width:700px; margin-left:10px; ">
	
	<table class="tbl_radius tbl_border" style="width:690px;">
	<tr>
		<td class="common_search_cell_header" nowrap style="width:120px;">
			進捗状況
		</td>
		<td class="cell_field">
			<span id="status_0" style="color: blue;"><marquee scrollamount="10">～現在データ出力中～　処理終了までしばらくお待ち下さい</marquee></span>
			<span id="status_1" style="display: none; color: red;">ダウンロードファイルの抽出が完了しました。<br>下のリンクを右クリックして「<% = cfGetSaveCommandName() %>」を選択して下さい。 </span>
			<span id="status_3" style="display: none; color: blue;">対象データは存在しませんでした</span>
			<span id="status_2" style="display: none; color: blue;">対象データの取得に失敗しました</span>
			<span id="status_999" style="display: none; color: red;"><% = MSG_ERR001 %></span>
			<span id="status_9999" style="display: none; color: red;">非同期通信に失敗しました</span>
		</td>
	</tr>
	<tr id="idTrDownloadFile" class="nodisp">
		<td class="common_search_cell_header" nowrap>
			ダウンロードファイル
		</td>
		<td class="cell_field" id="idDownloadFile">
			<div id="idDownloadFile"></div>
		</td>
	</tr>
    <% If apintFcMode = G_CON_FC_MODE_NORMAL Then %>
	    <tr>
		    <td class="common_search_cell_header" rowspan="20" nowrap>
			    ダウンロード条件
		    </td>
		    <tr><td class="cell_field"><div class="left" style="width:120px;">単位</div>： <% = apstrDisp_Tani %></td></tr>
	    </tr>
        <tr><td class="cell_field"><div class="left" style="width:120px;">対象データ</div>： <% = apstrDisp_TaishoData %></td></tr>
    <% Else %>
	    <tr>
		    <td class="common_search_cell_header" rowspan="20" nowrap>
			    ダウンロード条件
		    </td>
		    <tr><td class="cell_field"><div class="left" style="width:120px;">データ区分</div>： <% = apstrDisp_TaishoData %></td></tr>
	    </tr>
    <% End If %>
    <% If apintFcMode <> G_CON_FC_MODE_SEE Then %>
	    <tr><td class="cell_field"><div class="left" style="width:120px;">業態名</div>： <% =apstrGyotaiNm %></td></tr>
    <% End If %>
	<% If apintFcMode = G_CON_FC_MODE_SEE Then %>
	    <tr><td class="cell_field"><div class="left" style="width:120px;">企業名（R）</div>： <% = apstrKigyoNm %></td></tr>
	<% End If %>
	<% If aplngTani = P_CON_TANI_TENPO Then%>    	
	    <tr><td class="cell_field"><div class="left" style="width:120px;">店舗名</div>： <% = apstrTenpoNm %></td></tr>
	<% End If %>
	<% If apintOutputType = 1 Then%>
        <% If (aplngTani = P_CON_TANI_TENPO) And (aplngTaishoData = P_CON_TAISHO_MENU) Then %>
            <tr><td class="cell_field"><div class="left" style="width:120px;">ファイル出力形式</div>： <% = apstrDisp_FileType %></td></tr>
        <% End If %>
        <% If aplngHeader <> P_CON_MISENTAKU Then %>
	        <tr><td class="cell_field"><div class="left" style="width:120px;">固定長ﾍｯﾀﾞｰ出力</div>： <% = apstrDisp_Header %></td></tr>
        <% End If %>
    <% End If %>

    <% If aplngTenpoInfo <> P_CON_MISENTAKU Then %>
	    <tr><td class="cell_field"><div class="left" style="width:120px;"><% = apstrDisp_Tenpo_Title %>情報</div>： <% = apstrDisp_TenpoInfo %></td></tr>
    <% End If %>
    <% If aplngTenpoInfoItem <> P_CON_MISENTAKU Then %>
        <tr><td class="cell_field"><div class="left" style="width:120px;"><% = apstrDisp_Tenpo_Title %>情報出力項目</div>： <% = apstrDisp_TenpoInfoItem %></td></tr>	
    <% End If %>
    <% If aplngTenpoInfoFormat <> P_CON_MISENTAKU Then %>
        <tr><td class="cell_field"><div class="left" style="width:120px;"><% = apstrDisp_Tenpo_Title %>情報出力方式</div>： <% = apstrDisp_TenpoInfoFormat %></td></tr>
    <% End If %>
    <% If aplngMenuInfo <> P_CON_MISENTAKU Then %>
        <tr><td class="cell_field"><div class="left" style="width:120px;">重複ﾒﾆｭｰ情報出力</div>： <% = apstrDisp_MenuInfo %></td></tr>
    <% End If %>
    <% If aplngFileType = P_CON_FILETYPE_CSV Then %>
        <tr><td class="cell_field"><div class="left" style="width:120px;">ｿｰﾄ順</div>：
             <% If (apblnTenpoCdDisabledFlg = "false") Then %><% = apstrDisp_Tenpo_Title %>ｺｰﾄﾞ：<% = apstrDisp_Sort_Tenpo %>&nbsp;&nbsp;<% End If %>  
            ﾒﾆｭｰ部門ｺｰﾄﾞ：<% = apstrDisp_Sort_MenuBumon%> 
            &nbsp;&nbsp;ﾒﾆｭｰｺｰﾄﾞ：<% = apstrDisp_Sort_Menu%></td></tr>
    <% End If %>
    <% If aplngTaishoData = P_CON_TAISHO_MENU Then %>
        <tr><td class="cell_field"><div class="left" style="width:120px;">対象日</div>： <% =  apstrTargetDate %></td></tr>
    <% End If %>
	    
	</table>
	<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" style="margin:10px;display: none;" name="imgBack" alt="戻る" class="img_button right" />
</div>


</form>

<%
End Sub
%>
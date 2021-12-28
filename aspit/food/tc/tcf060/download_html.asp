<!-- download_html.asp -->

<%
'************************************************************************
'*  ファイル名  : download_html.asp
'*  機能概要    : ダウンロード時初期表示処理
'*  備考        : 
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>

<%
Sub asCreateHtml_Download()
'************************************************************************
'*	関数名			: Sub asCreateHtml_Download
'*	機能概要		: ダウンロード実行画面のHTML出力
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'************************************************************************
Dim xRowCount

	If apblnIsError Then
		Call asMake_MessageHtml(apstrMessage)
	Else
		Call asCreateHtml_DownloadMeisai()
	End If
	
End Sub

Sub asCreateHtml_DownloadMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DownloadMeisai
'*  機能概要    : ダウンロード実行画面の明細HTML
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<form action="./default.asp" method="post" id="frmConfig" name="frmConfig" target="_self" onsubmit="return false">
<%'戻るボタン%>


<div style="width:630px; margin-left:10px; ">
	
	<table class="tbl_radius tbl_border" width="620px">
	<tr>
		<td class="cell_header" width="120px">
			進捗状況
		</td>
		<td class="cell_field">
			<span id="status_0" style="color: blue;"><marquee scrollamount="10">～現在データ出力中～　処理終了までしばらくお待ち下さい</marquee></span>
			<span id="status_100" style="display: none; color: red;">ダウンロードファイルの抽出が完了しました。<br>下のリンクを右クリックして「<% = cfGetSaveCommandName() %>」を選択して下さい。 </span>
			<span id="status_998" style="display: none; color: blue;">対象データは存在しませんでした</span>
			<span id="status_999" style="display: none; color: red;"><% = MSG_ERR001 %></span>
			<span id="status_9999" style="display: none; color: red;">非同期通信に失敗しました</span>
			<span id="insertConfig" style="display: none; color: red;">登録が完了しました。</span>
		</td>
	</tr>
	<tr id="idTrDownloadFile" class="nodisp">
		<td class="cell_header" width="120px">
			ダウンロードファイル
		</td>
		<td class="cell_field" id="idDownloadFile">
			<div id="idDownloadFile"></div>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="24">
			ダウンロード条件
		</td>
		<td class="cell_field"><div class="left" style="width:140px;">対象データ			</div>： <% cwStr(Request("hidDataKbnName")) %></td>
	</tr>                                                                                               
    <tr><td class="cell_field"><div class="left" style="width:140px;">対象期間           	</div>： <% cwStr(Request("hidDLTargetDate")) %></td></tr>
    <tr><td class="cell_field"><div class="left" style="width:140px;">表示単位           	</div>： <% cwStr(Request("hidHyojiTanniKbnName")) %></td></tr>
	                                                                                                    
                                                                                                        
	<%If Not apblnIsTenpo Then%>                                                                        
	<tr><td class="cell_field"><div class="left" style="width:140px;">地区					</div>： <% cwStr(Request("hidChiku"))%></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">業態					</div>： <% cwStr(Request("hidGyotai"))%></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">店舗					</div>： <% cwStr(Request("hidTenpo"))%></td></tr>
	<%End If %>                                                                                         
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニューグループ		</div>： <% cwStr(Request("hidMenuGroup")) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニュー部門			</div>： <% cwStr(Request("hidMenuBumon")) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">生地名       			</div>： <% cwStr(Request("hidKijiName")) %></td></tr>
                                                                                                        
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニューコード		</div>： <% cwStr(Request("hidMenuCode")) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニュー名			</div>： <% cwStr(Request("hidMenuName")) %></td></tr>
    <tr><td class="cell_field"><div class="left" style="width:140px;">表示順       			</div>： <% cwStr(Request("hidHyojiJunName")) %></td></tr>
    <tr><td class="cell_field"><div class="left" style="width:140px;">ソート順       		</div>： <% cwStr(Request("hidSortJunName")) %></td></tr>

	</table>
	
	<input type="hidden" name="hidShoriMode" value="0">
	<input type="hidden" id="hidDataKbn"                name="hidDataKbn"               value="<% cwStr(Request("rdoDataKubun")) %>"/>
    <input type="hidden" id="hidDLFileName"             name="hidDLFileName"            value="<% cwStr(Request("idDLFileName")) %>"/>
    <input type="hidden" id="hidKikanKbn"               name="hidKikanKbn"              value="<% cwStr(Request("rdoKikanKubun")) %>"/>
	<input type="hidden" id="hidShiteiKbn"              name="hidShiteiKbn"             value="<% cwStr(Request("rdoShiteiKubun")) %>"/>
    <input type="hidden" id="hidDateFrom"               name="hidDateFrom"              value="<% cwStr(Request("hidRangeDateFrom")) %>"/>
	<input type="hidden" id="hidDateTo"                 name="hidDateTo"                value="<% cwStr(Request("hidRangeDateTo")) %>"/>
    <input type="hidden" id="hidHyojiTanniKbn"          name="hidHyojiTanniKbn"         value="<% cwStr(Request("rdoHyojiTanniKubun")) %>" />
    <input type="hidden" id="hidKijiName"               name="hidKijiName"              value="<% cwStr(Request("strKijiName")) %>"/>
    <input type="hidden" id="hidChiku"                  name="hidChiku"                 value="<% cwstr(Request("lngChiku")) %>" />
    <input type="hidden" id="hidGyotai"                 name="hidGyotai"                value="<% cwStr(Request("lngGyotai")) %>" />
    <input type="hidden" id="hidTenpo"                  name="hidTenpo"                 value="<% cwStr(Request("lngTenpo")) %>" />
    <input type="hidden" id="hidMenuGroup"              name="hidMenuGroup"             value="<% cwStr(Request("lngMenuGroup")) %>" />
    <input type="hidden" id="hidMenuBumon"              name="hidMenuBumon"             value="<% cwStr(Request("lngMenuBumon")) %>" />
    <input type="hidden" id="hidMenuCodeShiteiMethod"   name="hidMenuCodeShiteiMethod"  value="<% cwStr(Request("lngMenuCodeShiteiMethod")) %>"/>
    <input type="hidden" id="hidMenuCodeFrom"           name="hidMenuCodeFrom"          value="<% cwStr(Request("strMenuCodeFrom")) %>"/>
    <input type="hidden" id="hidMenuCodeTo"             name="hidMenuCodeTo"            value="<% cwStr(Request("strMenuCodeTo")) %>"/>
    <input type="hidden" id="hidMenuCode"               name="hidMenuCode"              value="<% cwStr(Request("strMenuCode")) %>"/>
    <input type="hidden" id="hidMenuName"               name="hidMenuName"              value="<% cwStr(Request("strMenuName")) %>"/>
    <input type="hidden" id="hidHyojiJun"               name="hidHyojiJun"              value="<% cwStr(Request("rdoHyojiJun")) %>"/>
    <input type="hidden" id="hidSortJun"                name="hidSortJun"               value="<% cwStr(Request("rdoSortJun")) %>"/>
	<input type="hidden" id="hidBackFlg"                name="hidBackFlg"               value="1" />
	
</div>

<div id="idBackToSelect" class="nodisp" style="width: 630px;">
	<img name="imgBackToSelect" src="<% cwStr(G_CON_IMG_BTN_SUB_RETURN) %>" alt="戻る" class="img_button left" style="margin-top:5px; float:right;"
	  />
</div>

</form>
<%
End Sub
%>
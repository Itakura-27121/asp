<!-- download_html.asp -->

<%
'************************************************************************
'*  ファイル名  : download_html.asp
'*  機能概要    : ダウンロード時初期表示処理
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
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
'*  更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
Dim xRowCount

	apintDataType = CInt(Request("hidDataType"))
	If apblnIsError Then
		Call asMake_MessageHtml(apstrMessage)
	Else
		Call asCreateHtml_DownloadMeisai()
	End If
	
	
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>


<%
End Sub

Sub asCreateHtml_DownloadMeisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DownloadMeisai
'*  機能概要    : ダウンロード実行画面の明細HTML
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.7.31  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
%>
<form action="default.asp" method="post" name="frmConfig" onsubmit="return false">
<%'戻るボタン%>

<div id="idBackToSelect" class="nodisp" style="width: 630px;">
	<img name="imgBackToSelect" src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button left" style="margin-top:5px; float:right;"
	  />
	<%If apintPatternFlg = 1 Then %>
	<img src="<% = P_CON_IMG_BTN_SAVE_DOWNLOAD_CONDITION %>" name="imgUpdateConfig" alt="上書保存" class="img_button right" style="margin:5px;" />
	<%End If %>
</div>

<div style="width:630px; margin-left:10px; ">
	
	<table class="tbl_radius tbl_border" width="620px">
	<colgroup>
		<col width="120px" />
		<col />
	</colgroup>
	<tr>
		<td class="cell_header">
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
		<td class="cell_header">
			ダウンロードファイル
		</td>
		<td class="cell_field" id="idDownloadFile">
			<div id="idDownloadFile"></div>
		</td>
	</tr>
	<tr>
		<td class="cell_header" rowspan="34">
			ダウンロード条件
		</td>
		<td class="cell_field"><div class="left" style="width:140px;">データ種別			</div>： <% = Request("hidDataTypeName") %></td>
	</tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">ダウンロードパターン	</div>： <% = Request("selDownLoadPattern") & "　" & Request("hidDLPatternName") %></td></tr>
	<%If apintDataType <> P_CON_DATA_MODE_TANAOROSHI And apintDataType <> P_CON_DATA_MODE_ZAIKO Then %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">レシピ展開       		</div>： <% = Request("hidOpenRecipeKbnName") %></td></tr>
	<%End If %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">ダウンロードファイル名</div>： <% = cfIIf(Request("txtDLFileName") = "", Request("txtDefaultDLFileName"), Request("txtDLFileName"))%></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">圧縮形式           	</div>： <% = Request("hidPressFormatName") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">対象期間           	</div>： <% = Request("hidDLTargetDate") %></td></tr>
	<%If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Or apintFcMode = G_CON_FC_MODE_SVR Then %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">企業					</div>： <% = Request("hidKigyoSelect") %></td></tr>
	<%End If %>
	<%If Trim(Session("wk_ComType")) <> CON_TENPO And apintDataType <> P_CON_DATA_MODE_FURIKAE Then%>
	<tr><td class="cell_field"><div class="left" style="width:140px;">地区					</div>： <% = Request("hidChikuSelect")%></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">業態					</div>： <% = Request("hidGyotaiSelect")%></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">店舗					</div>： <% = Request("hidTenpoSelect")%></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">部門					</div>： <% = Request("hidBumonSelect") %></td></tr>
	<%End If %>
	<%If apintDataType = P_CON_DATA_MODE_FURIKAE Then %>	      
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替元地区			</div>： <% = Request("hidMotoChikuSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替元業態           	</div>： <% = Request("hidMotoGyotaiSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替元店舗           	</div>： <% = Request("hidMotoTenpoSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替元部門           	</div>： <% = Request("hidMotoBumonSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替元科目           	</div>： <% = Request("hidMotoKamokuSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替先地区           	</div>： <% = Request("hidSakiChikuSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替先業態           	</div>： <% = Request("hidSakiGyotaiSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替先店舗           	</div>： <% = Request("hidSakiTenpoSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替先部門           	</div>： <% = Request("hidSakiBumonSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">振替先科目           	</div>： <% = Request("hidSakiKamokuSelect") %></td></tr>
	<%End If %>
	<%If apintDataType = P_CON_DATA_MODE_FURIKAE Or apintDataType = P_CON_DATA_MODE_HAIKI Or apintDataType = P_CON_DATA_MODE_URIAGE Then %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニューグループ		</div>： <% = Request("hidMenuGroupSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニュー部門			</div>： <% = Request("hidMenuBumonSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニュー分類1			</div>： <% = Request("hidMenuBunrui1Select") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニュー分類2			</div>： <% = Request("hidMenuBunrui2Select") %></td></tr>
		<%If apintDataType = P_CON_DATA_MODE_FURIKAE Then %>	      
		<tr><td class="cell_field"><div class="left" style="width:140px;">振替区分				</div>： <% = Request("hidFurikaeKbn") %></td></tr>
		<%End If %>
		<%If apintDataType = P_CON_DATA_MODE_HAIKI Then %>	      
		<tr><td class="cell_field"><div class="left" style="width:140px;">廃棄区分				</div>： <% = Request("hidHaikiKbn") %></td></tr>
		<%End If %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニューコード		</div>： <% = Request("hidMenuCode") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">メニュー名			</div>： <% = Request("hidMenuName") %></td></tr>
	<%End If %>
	<%If apintDataType = P_CON_DATA_MODE_FURIKAE Or apintDataType = P_CON_DATA_MODE_HAIKI Or apintDataType = P_CON_DATA_MODE_HANSEIHIN Then %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">食材抽出区分			</div>： <% = Request("hidOpenRecipeChk") %></td></tr>
	<%End If %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">食材分類【中分類】	</div>： <% = Request("hidDaiChuBunruiSelect") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">食材コード			</div>： <% = Request("hidShokuzaiCode") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">食材名				</div>： <% = Request("hidShokuzaiName") %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:140px;">半製品区分			</div>： <% = Request("hidHanSeihinKbn") %></td></tr>
	<%If apintDataType = P_CON_DATA_MODE_ZAIKO Then %>
	<tr><td class="cell_field"><div class="left" style="width:140px;">実績ゼロデータ		</div>： <% = Request("hidJissekiZero") %></td></tr>
	<%End If %>
	</table>
	
	<input type="hidden" name="hidShoriMode" value="0">
	<input type="hidden" name="hidDataType" id="hidDataType" value="<%= Request("hidDataType")%>">
	<input type="hidden" name="selKigyo" value="<%=Request("selKigyo") %>">
	<input type="hidden" name="hidPatternCd" id="hidPatternCd" value="<%=Request("selDownLoadPattern")%>">
	<input type="hidden" id="hidCreateDate" name="hidCreateDate" value="<% = apstrCreateDate %>"/>
	<input type="hidden" id="hidOpenRecipe" name="hidOpenRecipe" value="<% = Request("rdoOpenRecipe") %>"/>
	<input type="hidden" id="hidDLFileName" name="hidDLFileName" value="<% = Request("txtDLFileName") %>"/>
	<input type="hidden" id="hidArchiveType" name="hidArchiveType" value="<% = Request("rdoPressFormat") %>"/>
	<input type="hidden" id="hidDateKbn" name="hidDateKbn" value="<% = Request("rdoDateMode") %>"/>
	<input type="hidden" id="hidDLTargetDateFrom" name="hidDLTargetDateFrom" value="<% = Request("hidDLTargetDateFrom") %>"/>
	<input type="hidden" id="hidDLTargetDateTo" name="hidDLTargetDateTo" value="<% = Request("hidDLTargetDateTo") %>"/>
	<input type="hidden" id="hidPatternCd_Idx" name="hidPatternCd_Idx" value="<% = Request("hidPatternCd_Idx") %>"/>
	
</div>

</form>
<%
End Sub
%>
<!-- download_View2.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : download_View2.asp
'*  機能概要    : 入荷予定・実績ダウンロード：ダウンロード画面HTML出力asp(ダウンロード実行画面)
'*  備考        : 
'*  更新履歴    : Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*              : Rev 14.2.13 複数便対応 by 森川
'*              : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Sub asCreateDownloadHtml_Execute()
'************************************************************************
'*  関数名      : Sub asCreateDownloadHtml_Execute
'*  機能概要    : ダウンロード実行画面のHTML出力
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*              : Rev 14.2.13  複数便対応 by 森川
'*              : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xRowCount
	If apblnIsError Then
		Call asMake_MessageHtml_Height(apstrMessage, "50px")
		Response.Write "asCreateDownloadHtml_Execute"
		Exit Sub
	End If
	If apintFcMode = 2 Then
		xRowCount = 18
	Else
		If apblnIsTenpo Then
			xRowCount = 14
		Else
			xRowCount = 17
		End If
		If apblnHaisouPatternDispFlg Then
		    xRowCount = xRowCount + 1
		End If
' Add -S- Rev 14.5.15
		If apblnBumonDispFlg Then
		    xRowCount = xRowCount + 1
		End If
' Add -E- Rev 14.5.15
	End If
%>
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
		<td class="cell_header" rowspan="<% = xRowCount %>">
			ダウンロード条件
		</td>
		<td class="cell_field"><div class="left" style="width:110px;">DLパターン         </div>： <% = apstrDispDLPattern %></td>
	</tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">DLファイル名       </div>： <% = apstrDispDLFileName %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">圧縮形式           </div>： <% = afGetDispArchiveTypeName(apintArchiveType) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">対象日付           </div>： <% = afGetDispDateTypeName(apintDateType) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">対象期間           </div>： <% = apstrDispKikan %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">検品               </div>： <% = afGetDispKenpinName(apintKenpin) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">出荷確定           </div>： <% = afGetDispShukkaKakuteiName(apintShukkaKakutei) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">伝票               </div>： <% = afGetDispDenpyoName(apintDenpyo) %></td></tr>
	<% If Not(apblnIsTenpo) Then %>
	<% If apintFcMode = 2 Then %>
	<tr><td class="cell_field"><div class="left" style="width:110px;">企業               </div>： <% = apstrDispKigyo %></td></tr>
	<% End If %>
	<tr><td class="cell_field"><div class="left" style="width:110px;">地区               </div>： <% = apstrDispChiku %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">業態               </div>： <% = apstrDispGyotai %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">店舗               </div>： <% = apstrDispTenpo %></td></tr>
	<% End If %>
	<%If apblnBumonDispFlg = True Then %>
	<tr><td class="cell_field"><div class="left" style="width:110px;">部門               </div>： <% = apstrDispBumon %></td></tr>
	<%End If %>
	<tr><td class="cell_field"><div class="left" style="width:110px;">仕入先             </div>： <% = apstrDispShiiresaki %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">科目               </div>： <% = apstrDispKamoku %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">食材分類【】中分類 </div>： <% = apstrDispDaiChuBunrui %></td></tr>
	<%If apblnHaisouPatternDispFlg = True Then %>
	<tr><td class="cell_field"><div class="left" style="width:110px;">配送パターン名     </div>： <% = apstrDispHaisouPattern %></td></tr>
	<%End If %>
	<tr><td class="cell_field"><div class="left" style="width:110px;">食材コード         </div>： <% = afGetDispCodeName(apstrCodeFrom, apstrCodeTo) %></td></tr>
	<tr><td class="cell_field"><div class="left" style="width:110px;">食材名             </div>： <% = afGetDispName(apstrName) %></td></tr>
	</table>
	
	<%'戻るボタン%>
	<div id="idBackToSelect" class="nodisp">
		<img id="imgBackToSelect" src="<%= G_CON_IMG_BTN_SUB_RETURN%>" alt="戻る" class="img_button" style="margin-top:5px; float:right;"
		 onclick="frmBackToSelect.submit();" />
	</div>
</div>
<form name="frmBackToSelect" action="default.asp" method="post" target="_self">
	<input type="hidden" name="hidDispMode"   value="0">
	<input type="hidden" name="hidStep"  value="1">
	<input type="hidden" name="hidDLPattern"  value="<% = apstrDLPattern %>">
	<input type="hidden" name="hidDLFileName"  value="<% = apstrDLFileName %>">
	<input type="hidden" name="hidArchiveType"  value="<% = apintArchiveType %>">
	<input type="hidden" name="hidDateType"  value="<% = apintDateType %>">
	<input type="hidden" name="hidKikanType"  value="<% = apintKikanType %>">
	<input type="hidden" name="hidKikanF_Y"  value="<% = apstrKikanF_Y %>">
	<input type="hidden" name="hidKikanF_M"  value="<% = apstrKikanF_M %>">
	<input type="hidden" name="hidKikanF_D"  value="<% = apstrKikanF_D %>">
	<input type="hidden" name="hidKikanT_Y"  value="<% = apstrKikanT_Y %>">
	<input type="hidden" name="hidKikanT_M"  value="<% = apstrKikanT_M %>">
	<input type="hidden" name="hidKikanT_D"  value="<% = apstrKikanT_D %>">
	<input type="hidden" name="hidKenpin"  value="<% = apintKenpin %>">
	<input type="hidden" name="hidShukkaKakutei"  value="<% = apintShukkaKakutei %>">
	<input type="hidden" name="hidDenpyo"  value="<% = apintDenpyo %>">
	<input type="hidden" name="hidChiku"  value="<% = afFormatForBackToSelect(apstrChiku) %>">
	<input type="hidden" name="hidGyotai"  value="<% = afFormatForBackToSelect(apstrGyotai) %>">
	<input type="hidden" name="hidKigyo"  value="<% = apstrKigyo %>">
	<input type="hidden" name="hidTenpo"  value="<% = afFormatForBackToSelect(apstrTenpo) %>">
	<input type="hidden" name="hidBumon"  value="<% = afFormatForBackToSelect(apstrBumon) %>">
	<input type="hidden" name="hidShiiresaki"  value="<% = afFormatForBackToSelect(apstrShiiresaki) %>">
	<input type="hidden" name="hidKamoku"  value="<% = afFormatForBackToSelect(apstrKamoku) %>">
	<input type="hidden" name="hidDaiChuBunrui"  value="<% = afFormatForBackToSelect(apstrDaiChuBunrui) %>">
	<input type="hidden" name="hidHaisouPattern"  value="<% = afFormatForBackToSelect(apstrHaisouPattern) %>">
	<input type="hidden" name="hidCodeFrom"  value="<% = apstrCodeFrom %>">
	<input type="hidden" name="hidCodeTo"  value="<% = apstrCodeTo %>">
	<input type="hidden" name="hidName"  value="<% = apstrName %>">
	<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
	%>
</form>
<%
End Sub


Function afGetDispDLPatternName(ByVal vstrDLPattern)
'************************************************************************
'*	関数名			: Function afGetDispDLPatternName
'*	機能概要		: DLパターン名の取得
'*	引数			: ByVal vstrDLPattern :パターンCD(IN)
'*	戻り値			: DLパターン名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	afGetDispDLPatternName = vstrDLPattern
End Function

Function afGetDispArchiveTypeName(ByVal vintArchiveType)
'************************************************************************
'*	関数名			: Function afGetDispArchiveTypeName
'*	機能概要		: 圧縮形式名の取得
'*	引数			: ByVal vintArchiveType :圧縮形式CD(IN)
'*	戻り値			: 圧縮形式名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	Select Case vintArchiveType
	Case 1
		afGetDispArchiveTypeName = "CAB形式"
	Case 2
		afGetDispArchiveTypeName = "ZIP形式"
	Case 3
		afGetDispArchiveTypeName = "非圧縮"
	End Select
End Function

Function afGetDispDateTypeName(ByVal vintDateType)
'************************************************************************
'*	関数名			: Function afGetDispDateTypeName
'*	機能概要		: 対象日付名の取得
'*	引数			: ByVal vintDateType :対象日付CD(IN)
'*	戻り値			: 対象日付名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	Select Case vintDateType
	Case 1
		afGetDispDateTypeName = "発注日"
	Case 2
		afGetDispDateTypeName = "仕入日"
	Case 3
		afGetDispDateTypeName = "精算仕入日"
	End Select
End Function

Function afGetDispKenpinName(ByVal vintKenpin)
'************************************************************************
'*	関数名			: Function afGetDispKenpinName
'*	機能概要		: 検品名の取得
'*	引数			: ByVal vintKenpin :検品CD(IN)
'*	戻り値			: 検品名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	Select Case vintKenpin
	Case 1
		afGetDispKenpinName = "済"
	Case 0
		afGetDispKenpinName = "未"
	Case 9
		afGetDispKenpinName = "全て"
	End Select
End Function

Function afGetDispShukkaKakuteiName(ByVal vintShukkaKakutei)
'************************************************************************
'*	関数名			: Function afGetDispShukkaKakuteiName
'*	機能概要		: 出荷確定名の取得
'*	引数			: ByVal vintShukkaKakutei :出荷確定CD(IN)
'*	戻り値			: 出荷確定名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	Select Case vintShukkaKakutei
	Case 1
		afGetDispShukkaKakuteiName = "済"
	Case 0
		afGetDispShukkaKakuteiName = "未"
	Case 9
		afGetDispShukkaKakuteiName = "全て"
	End Select
End Function

Function afGetDispDenpyoName(ByVal vintDenpyo)
'************************************************************************
'*	関数名			: Function afGetDispDenpyoName
'*	機能概要		: 伝票名の取得
'*	引数			: ByVal vintDenpyo :伝票CD(IN)
'*	戻り値			: 伝票名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	Select Case vintDenpyo
	Case 1
		afGetDispDenpyoName = "発注入力分"
	Case 2
		afGetDispDenpyoName = "新規伝票"
	Case 3
		afGetDispDenpyoName = "追加伝票"
	Case 4
		afGetDispDenpyoName = "返品伝票"
	Case 9
		afGetDispDenpyoName = "全伝票"
	End Select
End Function

Function afGetDispCodeName(ByVal vstrCodeF, ByVal vstrCodeT)
'************************************************************************
'*	関数名			: Function afGetDispCodeName
'*	機能概要		: 食材コード名の取得
'*	引数			: ByVal vstrCodeF :食材コード(開始)(IN)
'*					: ByVal vstrCodeT :食材コード(終了)(IN)
'*	戻り値			: 食材コード名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	If vstrCodeF = "" Then
		If vstrCodeT = "" Then
			afGetDispCodeName = "指定無し"
		Else
			afGetDispCodeName = "～ " & vstrCodeT
		End If
	Else
		If vstrCodeT = "" Then
			afGetDispCodeName = vstrCodeF & " ～"
		Else
			If vstrCodeF = vstrCodeT Then
				afGetDispCodeName = vstrCodeF
			Else
				afGetDispCodeName = vstrCodeF & " ～ " & vstrCodeT
			End If
		End If
	End If
End Function

Function afGetDispName(ByVal vstrName)
'************************************************************************
'*	関数名			: Function afGetDispName
'*	機能概要		: 食材表示名の取得
'*	引数			: ByVal vstrName :食材表示CD(IN)
'*	戻り値			: 食材表示名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
	If vstrName = "" Then
		afGetDispName = "指定無し"
	Else
		afGetDispName = vstrName
	End If
End Function

Function afFormatForBackToSelect(ByVal vText)
'************************************************************************
'*	関数名			: Function afFormatForBackToSelect
'*	機能概要		: frmBackToSelect向けに値の整形
'*	引数			: ByVal vText  : 値(IN)
'*	戻り値			: 食材表示名
'*	備考			:
'*	更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'************************************************************************
Dim xValues
Dim xIdx
	xValues = Split(vText, ",")
	xStr = ""
	For xIdx = 0 To UBound(xValues)
		If xIdx > 0 Then
			xStr = xStr & ","
		End If
		xStr = xStr & Trim(xValues(xIdx))
	Next
	afFormatForBackToSelect = xStr
End Function
%>

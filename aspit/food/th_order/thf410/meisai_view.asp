<!-- meisai_view.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名      : list_ipad_view.asp
'*  機能概要        : 検索画面のHTML
'*  備考            : 
'*  更新履歴        : Rev 12.10.22 新規作成 by tamura
'*                  : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*                  : Rev 14.7.2   前回実行時刻の表示を追加 by 吉村
'*                  : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'*                  : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*                  : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************

Sub asHTMLMeisai_PC
'************************************************************************
'*  関数名      : Sub asHTMLMeisai_PC
'*  版数        : 005
'*  機能概要    : 明細表示(PC)
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加 by tamura
'*              : Rev 14.7.2   前回実行時刻の表示を追加 by 吉村
'*              : Rev 14.9.24  No.14_030 アメイズ発注量制限対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
Dim xCalculationFromMMDD
Dim xCalculationToMMDD
Dim xRow
Dim xTextType		'ﾃｷｽﾄﾀｲﾌﾟ(iPad:number / Android:text)
Dim xMeisaiCss		'明細部のスタイルシート (発注方法により変わる)
Dim xMeisaiKingakuCss

Dim xBackShiireCd	'ブレイク用仕入先CD (仕入先ヘッダ出力用)
Dim xBackHaisoPtnCd	'ブレイク用配送パターンCD (仕入先ヘッダ出力用)
Dim xDispShiireHead	'仕入先ヘッダ表示内容
	
	'ﾃｷｽﾄﾀｲﾌﾟ
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
		xTextType = "number"
	Else
		xTextType = "text"
	End If

	xCalculationFromMMDD = format(apstrCalculationFrom,"mm/dd")
	xCalculationToMMDD = format(apstrCalculationTo,"mm/dd")
	xBackShiireCd = 0
	
	
'■変数宣言
Dim xPage				'--- 現在ページ
Dim xPageMax			'--- 総ページ数
Dim xKensuInfomation	'--- 件数情報
Dim xVisibleBtnPrev		'--- 前のデータボタン表示スタイル
Dim xVisibleBtnNext		'--- 次のデータボタン表示スタイル

Dim xIdx
Dim xSubHeader			'--- ｻﾌﾞﾍｯﾀﾞｰ
Dim xShiiresakiCd		'--- 仕入先CD
Dim xHaisoPtnCd			'--- 配送ﾊﾟﾀｰﾝCD

Dim xMsg
Dim xNextTab
	
	xShiiresakiCd		= ""
	xHaisoPtnCd			= ""

	'On Error Resume Next
	
	'■ページ制御部
	if aplngRecCnt > 0 then
		'--- 現在ページ
		xPage = clng(aplngRecNum) / clng(apintHyojiKensu) + 1
		'--- 総ページ数
		xPageMax = (clng(aplngRecCnt) + clng(apintHyojiKensu) - 1) \ clng(apintHyojiKensu)

		'--- ページ遷移ボタン表示制御
		select case apstrHyojiResult
		case BUTTON_NONE
		'ボタン無し
			xVisibleBtnPrev = "hidden"
			xVisibleBtnNext = "hidden"
		case BUTTON_NEXT
		'次へボタン
			xVisibleBtnPrev = "hidden"
			xVisibleBtnNext = "visible"
		case BUTTON_BACK
		'前へボタン
			xVisibleBtnPrev = "visible"
			xVisibleBtnNext = "hidden"
		case BUTTON_BOTH
		'両ボタン
			xVisibleBtnPrev = "visible"
			xVisibleBtnNext = "visible"
		end select
	else
	'データ無し時
		'--- 現在ページ
		xPage = 1
		'--- 総ページ数
		xPageMax = 1
		
		'--- ページ遷移ボタン表示制御
		'ボタン無し
		xVisibleBtnPrev = "hidden"
		xVisibleBtnNext = "hidden"
	end if
	
	'--- 件数情報
	xKensuInfomation = "件数：" & aplngRecCnt & "件 "
	xKensuInfomation = xKensuInfomation & "（ <select id=""selPage"" name=""selPage"" class=""selNum2"">"
	For xIdx = 1 To xPageMax
		If xIdx = xPage Then
			xKensuInfomation = xKensuInfomation & "<option value=""" & xIdx & """ selected>" & xIdx & "</option>"
		Else
			xKensuInfomation = xKensuInfomation & "<option value=""" & xIdx & """>" & xIdx & "</option>"
		End If
	Next
	xKensuInfomation = xKensuInfomation & "</select> / " & xPageMax & " ページ）"
	
%>

<style type="text/css" media="all">
.cell_field_teiryohacchu {
	color: black;
	border: 1px #bbbbbb solid;
    padding: 0px 5px 0px 5px;
    vertical-align: middle;
    background: -webkit-gradient(linear, left top, left bottom, from(#a8ff8c), to(#79ff4c));
	filter:progid:DXImageTransform.Microsoft.Gradient(Enabled=1,GradientType=0,StartColorStr=#a8ff8c,EndColorStr=#79ff4c);
}
</style>
<%if cint(apintUriageJissekiDataNoneDayExsistFlag) = 1 or cint(apintUriageYosanDataNoneDayExsistFlag) = 1 then%>
<table>
<tr>
	<td NOWRAP align="left" valign="top">
		<span  class="forMessage">
			<%
			xMsg = "・"
			if cint(apintUriageJissekiDataNoneDayExsistFlag) = 1 then
				xMsg = xMsg & "売上実績が未入力の日が存在します。（売上実績参照期間：" & apstrSansyoUriageYosanFromDate & "～" & apstrSansyoUriageYosanToDate & "）"
			end if
			if cint(apintUriageYosanDataNoneDayExsistFlag) = 1 then
				if cint(apintUriageJissekiDataNoneDayExsistFlag) = 1 then
					xMsg = xMsg & "<br>・"
				end if
				xMsg = xMsg & "売上予算が未入力の日が存在します。（売上予算参照期間：" & apstrYosokuUriageYosanFromDate & "～" & apstrYosokuUriageYosanToDate & "）"
			end if
			%>
			<%=xMsg%>
		</span>
	</td>
</tr>
</table>
<%end if%>
<div id="divFoodMeisaiBody" class="foodMeisaiBody">
	<table>
	<tr>
		<td>
			<input type="button" name="jissekiari_kontanaminyuryoku" style="font-size:18pt;width:40px;height:30px;color:blue;" value="W"
			 onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_TANAOROSIMI%>)" >　前回棚卸または今回棚卸未実施　　
			<input type="button" name="siyosumainasu" style="font-size:18pt;width:40px;height:30px;color:red;" value="E"
			 onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_MIKENPIN_SIYOSUMAINASU%>)">　使用数(前回棚卸数＋入荷済数＜今回棚卸数)ﾏｲﾅｽ　　
			<input type="button" name="teisei_ari" style="font-size:14pt;width:110px;height:30px;color:black;" value="訂正分表示"
			 onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_HACHUTEISEI%>)"/>　　
			<input type="button" name="all_disp" style="font-size:14pt;width:110px;height:30px;color:black;" value="全件表示"
			 onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_ALL%>)"/>
		</td>
		<% If apstrLastUpdateDate <> "" Then %>
		<td>
			<div class="divKensakuJyoken" style="margin : 5px;">
				前回実行時刻 ：
				<span style="margin-left: 8px"><% = apstrLastUpdateDate %></span>
			</div>
		</td>
		<% End If %>
	</tr>
	</table>
	<table width="1129px">
		<%'--- その他ﾎﾞﾀﾝ表示 %>
		<tr>
			<td width="140px" class="cell_left">
				<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchCopyDestPrev" alt="前のデータ" class="img_button"
				 style="visibility:<% = xVisibleBtnPrev %>;" />
			</td>
			<td width="400px">
				<table width="100%">
				<tr>
					<td class="cell_header cell_center" nowrap><% = xKensuInfomation %></td>
				</tr>
				</table>
			</td>
			<td width="140px" class="cell_right">
				<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchCopyDestNext" alt="次のデータ" class="img_button"
				 style="visibility:<% = xVisibleBtnNext %>;" />
			</td>
			<td width="400px" class="cell_right">
				<table>
					<tr>
						<td width="10px">
							&nbsp;
						</td>
						<td width="10px" class="cell_field_teiryofixed cell_left">
							&nbsp;
						</td>
						<td width="*" nowrap>
							&nbsp;定量（固定）
						</td>
						<td width="10px">
							&nbsp;
						</td>
						<td width="10px" class="cell_field_teiryohacchu cell_left">
							&nbsp;
						</td>
						<td width="*" nowrap>
							&nbsp;定量（売上連動）
						</td>
						<td width="10px">
							&nbsp;
						</td>
						<td width="10px" class="cell_field cell_left">
							&nbsp;
						</td>
						<td width="*" nowrap>
							&nbsp;使用量予測
						</td>
						<td width="10px">
							&nbsp;
						</td>
					</tr>
				</table>
			</td>
			<td width="*">
				&nbsp;
			</td>
			<td>
			</td>
		</tr>
	</table>
	
	<table class="tbl_radius tbl_shadow tbl_border"  width="1129px">
		<colgroup>
			<col width="9%" />
			<col width="*" />
			<col width="5%" />
			<col width="5%" />
			<col width="5%" />
			<col width="7%" />
			<col width="10%" />
			<col width="6%" />
			<col width="5%" />
			<col width="5%" />
			<col width="5%" />
			<col width="5%" />
		</colgroup>
		<tr class="cell_header cell_center">
			<td class="cell_header cell_center">食材コード</td>
			<td class="cell_header cell_center">食材名【規格】</td>
			<td class="cell_header cell_center">前回<br>棚卸数</td>
			<td class="cell_header cell_center">入荷<br>済数</td>
			<td class="cell_header cell_center">今回<br>棚卸数</td>
			<td class="cell_header cell_center">予測数</td>
			<td class="cell_header cell_center">発注数<br>(<%=xCalculationFromMMDD%>～<%=xCalculationToMMDD%>)</td>
			<td class="cell_header cell_center">入荷<br>予定数</td>
			<td class="cell_header cell_center">発注<br>単位</td>
			<td class="cell_header cell_center">入数</td>
			<td class="cell_header cell_center">単価</td>
			<td class="cell_header cell_center">金額</td>
		</tr>
<%if aplngRecCnt > 0 then%>
	<%for xRow = 0 to ubound(apstrHyojiTbl,2)%>
			<%
			'表示食材名設定
			Dim xFoodName
			xFoodName = cfSetSpace(apstrHyojiTbl(G_CON_KIGYOSYOKUZAINM, xRow))
			'　規格が有る場合表示
			If Not ((apstrHyojiTbl(G_CON_KIKAKUNM, xRow) = "") Or Isnull(apstrHyojiTbl(G_CON_KIKAKUNM, xRow))) Then
				xFoodName = xFoodName & "【" & apstrHyojiTbl(G_CON_KIKAKUNM, xRow) & "】"
			End If
			'インデックス
			Dim index
			Dim index2
			index  = Right("000" & CStr(xRow), 3)
			index2 = Right("000" & CStr(xRow+1), 3)
			'計算数量(予測量)
			Dim xMathAmount
			xMathAmount = CStr(apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow))

			'発注数量
			Dim xAmount
			Dim xAmountKingakuKeisanyo
			'予測期間発注予定数と訂正後発注数が0の場合は空表示
			if CStr(apstrHyojiTbl(G_CON_HSU,xRow)) = "0" and  CStr(apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow)) = "0" then
				xAmount = ""
			else
				xAmount = CStr(apstrHyojiTbl(G_CON_HSU,xRow))
			end if
			xAmountKingakuKeisanyo = CStr(apstrHyojiTbl(G_CON_HSU,xRow))
			
			'ENTERKEY押下時、次のﾃｷｽﾄﾎﾞｯｸｽへフォーカス移動
			if xRow = Ubound(apstrHyojiTbl,2) then
				if (aplngRecNum+cint(apintHyojiKensu)-1)\apintHyojiKensu+1<>1 then
					xNextTab="$('#btnSearchCopyDestPrev').click();"
				end if
				if aplngRecNum/apintHyojiKensu+1 < (Clng(aplngRecCnt)+apintHyojiKensu-1)\apintHyojiKensu then
					xNextTab="$('#btnSearchCopyDestNext').click();"
				end if
			else
				if xBackShiireCd <> clng(apstrHyojiTbl(G_CON_SHIIRECD, xRow)) or xBackHaisoPtnCd <> clng(apstrHyojiTbl(G_CON_HAISOCD, xRow)) then
					xNextTab="document.getElementById('inputFoodAmount_"  & index2 & "').focus();"
				else
					xNextTab="document.getElementById('inputFoodAmount_"  & index & "').focus();"
				end if
			end if
				
			%>			
	<%'仕入先ヘッダ (発注分類が選択なしの場合のみ)%>
	<%If apintSelBunrui = "0" then%>
		<%if xBackShiireCd <> clng(apstrHyojiTbl(G_CON_SHIIRECD, xRow)) or xBackHaisoPtnCd <> clng(apstrHyojiTbl(G_CON_HAISOCD, xRow)) then%>
			<%xDispShiireHead = "&nbsp;&nbsp;仕入先名：" & cfSetSpace(apstrHyojiTbl(G_CON_SHIIRENM, xRow))
			  if cint(apstrHyojiTbl(G_CON_HAISOCD, xRow)) = 0 then
				xDispShiireHead = xDispShiireHead & "&nbsp;(基本配送)"
			  else
				xDispShiireHead = xDispShiireHead & "&nbsp;(" & cfSetSpace(apstrHyojiTbl(G_CON_HAISONM, xRow)) & ")"
			  end if		
			%>
			<tr>
				<td colspan="12" class="cell_shiire_header_PC cell_left"><%=xDispShiireHead%></td>
			</tr>
		<%end if%>
	<%end if%>
		<%'発注方法によりスタイルシートを変更%>
		<%
		Select Case cint(apstrHyojiTbl(G_CON_H_KEISAMHOUHOU, xRow))
		Case 1 '定量（売上連動）
			xMeisaiCss = " cell_field_teiryohacchu"
			xMeisaiKingakuCss = " cell_field_teiryohacchu_kingaku"
		Case 5 '定量（固定）
			xMeisaiCss = " cell_field_teiryofixed"
			xMeisaiKingakuCss = " cell_field_teiryofixed_kingaku"
		Case Else
			xMeisaiCss = ""
			xMeisaiKingakuCss = ""
		End Select
		%>
		<tr>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%= cfSetSpace(apstrHyojiTbl(G_CON_KIGYOSYOKUZAICD, xRow))%>
			</td>
			<td class="cell_left cell_field <%=xMeisaiCss%>" style="font-weight:bold;">
				<%= xFoodName%>	
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%if apstrHyojiTbl(G_CON_TEMPWK_ZENTANAMIJISSI,xRow) <> "1" then %>
					<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_ZENTANASU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1)%>
					<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
						<%if cint(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> 1 then%>
							<br>(<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_ZENTANASU,xRow),1)%>)
						<%end if%>
					<%end if%>
				<%else%>
					&nbsp;
				<%end if%>
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%if cint(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANSIIRESU,xRow)) > 0 then %>
					<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANSIIRESU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1)%>
					<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
						<%if cint(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> 1 then%>
							<br>(<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANSIIRESU,xRow),1)%>)
						<%end if%>
					<%end if%>
				<%else%>
					<%if cint(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANMIKENPINSU,xRow)) > 0 then%>
						[<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_SANSYOKIKANMIKENPINSU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1)%>]
					<%else%>
						&nbsp;
					<%end if%>
				<%end if%>
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%if apstrHyojiTbl(G_CON_TEMPWK_KONTANAMIJISSI,xRow) <> "1" then %>
					<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_KONTANASU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1)%>
					<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
						<%if cint(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> 1 then%>
							<br>(<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_KONTANASU,xRow),1)%>)
						<%end if%>
					<%end if%>
				<%else%>
					&nbsp;
				<%end if%>
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%= apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow)%>
				<%'　入り数が1以外、かつ予測数が0以外の場合表示%>
				<%If cfSetSpace(apstrHyojiTbl(G_CON_H_IRISU, xRow)) <> "1" And apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow) <> "0" Then%>
				(<%= apstrHyojiTbl(G_CON_H_IRISU, xRow) * apstrHyojiTbl(G_CON_YOSOKUHYOTEISU,xRow) %>)
				<%End If%>
			</td>
			<td class="cell_left cell_field <%=xMeisaiCss%>">
				<input type="<%=xTextType%>" style="text-align:right;" class="txtNum9" maxlength="9" id="inputFoodAmount_<%=index%>" name="txtHacchuryo<%=xRow%>"
				 value="<%= xAmount%>"  onkeyup="if(window.event.keyCode==13){<%=xNextTab%>}" 
				 onblur="asKingakuKeisan(inputFoodAmount_<%=index%>,<%=ccur(apstrHyojiTbl(G_CON_H_IRISU, xRow))%>,<%=ccur(apstrHyojiTbl(G_CON_TENPOBAIKA, xRow))%>,hidKingaku<%=index%>,kingakuMeisai<%=index%>);asSetErrorImage(this.value,'<%=index%>');" onFocus="this.select();"/>
				<span id="spanErrorImage_<%=index%>">
				<%if cint(apstrHyojiTbl(G_CON_TEMPWK_HACHUSUHUSEIFLG, xRow)) = 1 then%>
					<span style='color:red;font-weight:bold;'>E</span>
				<%else%>
					<%if cint(apstrHyojiTbl(G_CON_TEMPWK_TANAOROSIMIJISSIFLG, xRow)) = 1 then%>
						<span style='color:blue;font-weight:bold;'>W</span>
					<%else%>
						&nbsp;
					<%end if%>
				<%end if%>
				</span>
				<input type="hidden" id="hidAmountLimit_<%=index%>" value="<%=apstrHyojiTbl(G_CON_TEMPWK_AMOUNT_LIMIT, xRow)%>">
				<input type="hidden" id="hidHachuSuHuseiFlag<%=index%>" name="hidHachuSuHuseiFlag<%=index%>" value="<%=apstrHyojiTbl(G_CON_TEMPWK_HACHUSUHUSEIFLG, xRow)%>">
				<input type="hidden" id="hidTanaorosiMijissiFlag<%=index%>" name="hidTanaorosiMijissiFlag<%=index%>" value="<%=apstrHyojiTbl(G_CON_TEMPWK_TANAOROSIMIJISSIFLG, xRow)%>">
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%if cint(apstrHyojiTbl(G_CON_TEMPWK_YOSOKUKIKANNYUKASU,xRow)) > 0 then %>
					<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_YOSOKUKIKANNYUKASU,xRow) / apstrHyojiTbl(G_CON_H_IRISU, xRow),1)%>
					<%if cint(apintTankaTaniHyojiFlag) = 1 then%>
						<br>(<%= cfRoundFormatNumber(apstrHyojiTbl(G_CON_TEMPWK_YOSOKUKIKANNYUKASU,xRow),1)%>)
					<%end if%>
				<%else%>
					&nbsp;
				<%end if%>
			</td>
			<td class="cell_center cell_field <%=xMeisaiCss%>" style="font-weight:bold;">
				<%= cfSetSpace(apstrHyojiTbl(G_CON_H_TANI, xRow))%>
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%= cfSetSpace(apstrHyojiTbl(G_CON_H_IRISU, xRow))%>
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>">
				<%= cfSetSpace(apstrHyojiTbl(G_CON_TENPOBAIKA, xRow))%>
			</td>
			<td class="cell_right cell_field <%=xMeisaiCss%>" id="kingakuMeisai<%=index%>">
				<%= cfSetSpace(FormatNumber(apstrHyojiTbl(G_CON_TEMPWK_KINGAKU, xRow), 0, -1, 0, -1))%>
			</td>
		</tr>
		<%'ワーク更新時に利用するデータ%>
		<input type="hidden" id="hidSyokuzaiCd<%=index%>" name="hidSyokuzaiCd<%=xRow%>" value="<%= cfSetSpace(apstrHyojiTbl(G_CON_KIGYOSYOKUZAICD, xRow))%>" />
	
		<%'金額チェックに利用するデータ（javascriptで使用）%>
		<input type="hidden" id="hidKingaku<%=index%>" name="hidKingaku<%=index%>" value="<%= xAmountKingakuKeisanyo * apstrHyojiTbl(G_CON_H_IRISU, xRow) * apstrHyojiTbl(G_CON_TENPOBAIKA, xRow)%>"/>
		<input type="hidden" id="hidIrisu<%=index%>" name="hidIrisu<%=index%>" value="<%= cfSetSpace(apstrHyojiTbl(G_CON_H_IRISU, xRow))%>" />
		<input type="hidden" id="hidTenpoBaika<%=index%>" name="hidTenpoBaika<%=index%>" value="<%= cfSetSpace(apstrHyojiTbl(G_CON_TENPOBAIKA, xRow))%>" />
		<%'仕入先ヘッダ用処理 (発注分類が選択なしの場合のみ)%>
		<%If apintSelBunrui = "0" then%>
			<%'比較仕入先CDをストック%>
			<%xBackShiireCd = clng(apstrHyojiTbl(G_CON_SHIIRECD, xRow))%>
			<%'比較配送パターンCDをストック%>
			<%xBackHaisoPtnCd = clng(apstrHyojiTbl(G_CON_HAISOCD, xRow))%>
		<%end if%>
	<%Next%>
<%end if%>
	</table>
	<table class="tbl_radius tbl_shadow"  width="1050px">
		<tr>
			<td colspan="8" class="cell_left" width="100%">
				<!--※( ) 内は、単価単位の数量です。 発注単位の数量換算は、小数第二を四捨五入しております。ただし、発注数(予測数)を除く。-->
			</td>
		</tr>
	</table>
	<input type="hidden" id="hidKensu" name="hidKensu" value="<%= xRow%>">	
	<input type="hidden" id="hidAllSyokuzaiCds" name="hidAllSyokuzaiCds">
	<input type="hidden" id="hidAllHattyuryos" name="hidAllHattyuryos">
	<input type="hidden" id="hidMeisaiTankaTaniHyojiFlag" name="hidMeisaiTankaTaniHyojiFlag" value="<%=apintTankaTaniHyojiFlag%>">
</div>
<%
end sub
%>
<%
Sub asMakeMeisaiHTML_PC()
'************************************************************************
'*  関数名      : Sub asMakeMeisaiHTML_PC() 
'*  版数        : 001
'*  機能概要    : 表示配列のHTML文作成(PC向け)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.7.2   前回実行時刻の取得を追加 by 吉村
'************************************************************************
	Dim xButtonNext
	Dim xButtonBack
	Dim xIdx
	
	'改ページボタン表示判別
%>
<html>
<head>
<%
call asMeisaiJavaScript_PC
call csRoundNumber
%>
</head>
<body>
	<%'ヘッダ部%>
	<div id="header">
	</div>

	<%'明細部%>
	<div id="wrapper">
	    <div id="scroller">
			<form action="javascript:void(0);" method="post" id="frmKoushin" name="frmKoushin" action="meisai_ctrl.asp" target="_self">
				<input type="hidden" id="hidPageHoukou" name="hidPageHoukou" value="<%= apintPageHoukou%>">
				<input type="hidden" id="hidRecNum" name="hidRecNum" value="<%= aplngRecNum%>">
				<input type="hidden" id="hidSelPage" name="hidSelPage" value="<%= aplngSelPage%>">				
				<input type="hidden" id="hidPageHoukou" name="hidPageHoukou" value="<%= apintPageHoukou%>">
				<input type="hidden" name="chkBtnDisp" value="<%= Request("chkBtnDisp")%>">
				<input type="hidden" id="hidPhase" name="hidPhase">
				<input type="hidden" name="hidID" value="<%= apstrID%>">
				<input type="hidden" name="hidDateTime" value="<%= apstrSysDate%>">
				<input type="hidden" name="selTenpo" value="<%= aplngTenpoCd%>">
				<input type="hidden" name="selBumon" value="<%= aplngBumonCd%>">
				<input type="hidden" name="selYearReferenceFrom" value="<%= apintYearReferenceFrom%>">
				<input type="hidden" name="selMonthReferenceFrom" value="<%= apintMonthReferenceFrom%>">
				<input type="hidden" name="selDayReferenceFrom" value="<%= apintDayReferenceFrom%>">
				<input type="hidden" name="selYearReferenceTo" value="<%= apintYearReferenceTo%>">
				<input type="hidden" name="selMonthReferenceTo" value="<%= apintMonthReferenceTo%>">
				<input type="hidden" name="selDayReferenceTo" value="<%= apintDayReferenceTo%>">
				<input type="hidden" name="selYearCalculationFrom" value="<%= apintYearCalculationFrom%>">
				<input type="hidden" name="selMonthCalculationFrom" value="<%= apintMonthCalculationFrom%>">
				<input type="hidden" name="selDayCalculationFrom" value="<%= apintDayCalculationFrom%>">
				<input type="hidden" name="selYearCalculationTo" value="<%= apintYearCalculationTo%>">
				<input type="hidden" name="selMonthCalculationTo" value="<%= apintMonthCalculationTo%>">
				<input type="hidden" name="selDayCalculationTo" value="<%= apintDayCalculationTo%>">
				<input type="hidden" name="selBunrui" value="<%= apintSelBunrui%>">
				<input type="hidden" name="selShiire" value="<%= apintSelShiire%>">
				<input type="hidden" name="selKensu" value="<%= apintHyojiKensu%>">
				<input type="hidden" name="hidChkTime" value="<%= agstrChkTime%>">	
				<input type="hidden" name="hidDispNoHeaderFlg" value="<%= apintDispNoHeaderFlg%>">
				<input type="hidden" name="hidUriageJissekiDataNoneDayExsistFlag" id="hidUriageJissekiDataNoneDayExsistFlag" value="<%= apintUriageJissekiDataNoneDayExsistFlag%>">
				<input type="hidden" name="hidSansyoUriageYosanFromDate"          id="hidSansyoUriageYosanFromDate"          value="<%= apstrSansyoUriageYosanFromDate%>">
				<input type="hidden" name="hidSansyoUriageYosanToDate"            id="hidSansyoUriageYosanToDate"            value="<%= apstrSansyoUriageYosanToDate%>">
				<input type="hidden" name="hidUriageYosanDataNoneDayExsistFlag"   id="hidUriageYosanDataNoneDayExsistFlag"   value="<%= apintUriageYosanDataNoneDayExsistFlag%>">
				<input type="hidden" name="hidYosokuUriageYosanFromDate"          id="hidYosokuUriageYosanFromDate"          value="<%= apstrYosokuUriageYosanFromDate%>">
				<input type="hidden" name="hidYosokuUriageYosanToDate"            id="hidYosokuUriageYosanToDate"            value="<%= apstrYosokuUriageYosanToDate%>">
				<% If aplngRecCnt > 0 Then %>
				<input type="hidden" name="hidActionPhase" id="hidActionPhase" value="<% = apintActionPhase %>">
				<% End If %>
				<%Call asHTMLMeisai_PC()%>
			</form>
	    </div>
	</div>
<script Language="JavaScript">
<!--
$(function () {
	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
	asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
	asjSetImgUpdateDisplay(1);		// 更新ボタン
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
	$("#hidUpdateMsgFlg").val(1);
	$("#divMeisai").show();	
	$('#inputFoodAmount_000').focus();
})


    // 加減算ボタン押下時処理 (iOs4 で反応がなくなったため、meisai_common_js から移行)
    $(".btnAmountAdd, .btnAmountMinus").click(function(){
        var oldAmount
        var newAmount
        if ($(this).val() == "＋") {
            // 加算処理
            oldAmount = $("#" + $(this).attr("id").replace("Add", "")).val();
            if (oldAmount == "") {
                newAmount = 1;
            } else {
                newAmount = parseFloat(oldAmount) + 1;
            }
            $("#" + $(this).attr("id").replace("Add", "")).val(newAmount);
            $("#" + $(this).attr("id").replace("Add", "")).change();
        } else {
             // 減算処理
            var oldAmount = $("#" + $(this).attr("id").replace("Minus", "")).val();
            if (oldAmount == "") {
                newAmount = "";
            } else {
                newAmount = parseFloat(oldAmount) - 1;
                if (newAmount < 0) {
                    newAmount = 0;
                }
            }
            $("#" + $(this).attr("id").replace("Minus", "")).val(newAmount);
            $("#" + $(this).attr("id").replace("Minus", "")).change();
        }
    });
    
//-->
</script>
</body>
</html>
<%
End Sub
%>
<%
Sub asKoushinHTML(apintErr,apstrShime)
'************************************************************************
'*  関数名		: Sub asKoushinHTML() 
'*  版数		: 001
'*  機能概要	: 更新/更新不可HTML文作成
'*  引数		: apintErr HTML選択コード, apstrShime 締時刻
'*  戻り値		: 無し
'*  備考		:
'*	更新履歴    : Rev 12.10.22  新規作成 by tamura
'*	            : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'************************************************************************
	Dim xMsg
	Dim xOnLoad
	
	if apintErr = "" then
		apintErr = 99
	end if
	Select Case apintErr
		Case 0
			xMsg = "締時間をまたいでの発注入力はできません"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 1
			xMsg = "発注データの更新に失敗しました"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 2
			xMsg = "発注データを確かに更新しました"
			xOnLoad = "CommandRedrawNone();KoushinBox();DelWkTime();"
		Case 4
			xMsg = "他ユーザからの更新がありました<br>検索からやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 5
			xMsg = "更新するデータがありませんでした"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 6
			xMsg = "締時間を過ぎています。発注量計算期間を変更してください。"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 7
			xMsg = "配送情報が変更されています。発注状況一覧よりやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 8
			xMsg = "一部の食材はすでに締められています<br>検索からやり直してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 11
			xMsg = "発注基本設定マスタに必要なデータが存在しませんでした"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 12
			xMsg = apstrMessage
		Case 13
			xMsg = "未検品の伝票があります。<br>検品処理を行ってください。"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 14
			xMsg = MSG_INF028
		Case 90
			xMsg = "検索データはありませんでした"
			xOnLoad = "CommandRedrawKoushinOK();DelWkTime();"
		Case 91
			xMsg = "発注予測対象データはありませんでした"
			xOnLoad = "CommandRedrawKoushinOK();DelWkTime();"
		Case 97
			xMsg = MSG_ERR057
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case 98
			xMsg = MSG_ERR062
			xOnLoad = "CommandRedrawNone();DelWkTime();"
		Case else	'(99)
			xMsg = "処理がタイムアウトになりました<br>時間を置いて再度実行してください"
			xOnLoad = "CommandRedrawNone();DelWkTime();"
	End Select
		
	'HTML作成
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call asHTMLMeisaiError_iPad(xMsg,apintErr)
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Call asHTMLMeisaiError_iPhone(xMsg,apintErr)
		Exit Sub
	End If
	'PC
%>
<script Language="JavaScript">
<!--
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidDispPhase=<% = Request("hidDispPhase") %>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraKensaku.document.frmKensaku.hidChkTime.value = "<% = agstrChkTime %>";
	parent.fraCommand.location.href="command.asp?hidDispPhase=<% = Request("hidDispPhase") %>"
}
//更新前チェック(ダミー)
function ChkKoushin()
{	
	return true;
}
function DelWkTime(){
	parent.fraKensaku.document.frmKensaku.hidWkTime.value=''
}
history.forward();	//ブラウザの戻るボタンを無効化

//-->
</script>
</head>

<div style="width:80%;height:200px;">
<%If apintErr = 90 Then%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" width="100%" height="200px">
<%Else%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" width="100%" height="200px">
<%End If%>
<tr align="center">
	<td NOWRAP width="100%" height="200px" align="center" valign="middle">
			<span class="forMessage"><% = xMsg %></span>
			<%If apintErr = 13 Then%>
				<br><br>
				<span class="forLinkText" onclick="location.href='../../gs/gsf030/default.asp';">
					未検品一覧へ遷移
				</span>
			<%End If%>
	</td>
</tr>
</table>
<%If apintErr = 90 Then%>
<form action="javascript:void(0);" method="post" name="frmKoushin" target="_self">
	<input type="hidden" name="hidPhase">	
</form>
<%End If%>
</div>
<script Language="JavaScript">
<!--
$(function () {
	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
	asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン	
	asjSetImgUpdateDisplay(0);		// 更新ボタン
	// Wait画像表示
	$("#Ajax_divWait").hide();	
	$("#hidUpdateMsgFlg").val(0);
	//$("#divMeisai").show();	
	$("#divUpdate").show();	
})
//-->
</script>
<%
End Sub
%>
<%
Sub asHTMLReturnForm_Webkit()
'************************************************************************
'*  関数名　　: Sub asHTMLReturnForm_Webkit() 
'*  機能概要　: 戻るフォームの作成(Webkit向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'************************************************************************
%>
<%'ﾄｯﾌﾟ画面に戻る%>
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmBackTop" target="_self" onsubmit="return false">
</form>
<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmBackMenu" target="_self">
</form>
<%'検索画面に戻る%>
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
  'ﾀﾌﾞﾚｯﾄ%>
<form action="list_ipad_ctrl.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'ｽﾏｰﾄﾌｫﾝ%>
<form action="list_iphone.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
	<input type="hidden" name="selTenpo" value="<%= aplngTenpoCd%>">
	<input type="hidden" name="selBumon" value="<%= aplngBumonCd%>">
	<input type="hidden" name="selYearReferenceFrom" value="<%= apintYearReferenceFrom%>">
	<input type="hidden" name="selMonthReferenceFrom" value="<%= apintMonthReferenceFrom%>">
	<input type="hidden" name="selDayReferenceFrom" value="<%= apintDayReferenceFrom%>">
	<input type="hidden" name="selYearReferenceTo" value="<%= apintYearReferenceTo%>">
	<input type="hidden" name="selMonthReferenceTo" value="<%= apintMonthReferenceTo%>">
	<input type="hidden" name="selDayReferenceTo" value="<%= apintDayReferenceTo%>">
	<input type="hidden" name="selYearCalculationFrom" value="<%= apintYearCalculationFrom%>">
	<input type="hidden" name="selMonthCalculationFrom" value="<%= apintMonthCalculationFrom%>">
	<input type="hidden" name="selDayCalculationFrom" value="<%= apintDayCalculationFrom%>">
	<input type="hidden" name="selYearCalculationTo" value="<%= apintYearCalculationTo%>">
	<input type="hidden" name="selMonthCalculationTo" value="<%= apintMonthCalculationTo%>">
	<input type="hidden" name="selDayCalculationTo" value="<%= apintDayCalculationTo%>">
	<input type="hidden" name="selBunrui" value="<%= apintSelBunrui%>">
	<input type="hidden" name="selShiire" value="<%= apintSelShiire%>">
	<input type="hidden" name="selKensu" value="<%= apintHyojiKensu%>">
</form>

<%
End Sub
%>

<%
Sub asTimeoutHTML_PC()
'************************************************************************
'*  関数名　　: Sub asTimeoutHTML_PC() 
'*  版数　　　: 001
'*  機能概要　: 仕入先に締時刻が過ぎているものがあった時のHTML文作成
'*  引数　　　: apintWhich 0=読み込み時のエラー, 1=更新時のエラー
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'*            : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
	Dim xIdx
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= TH_CSS %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<body>
<table width="100%" height="90%" align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP align="center" valign="top">
		<span class="forMessage">
			<br>更新が終了しました。<br><br>締時間が過ぎています。以下の発注データは更新できませんでした。
		</span><br>
		<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td class="cell_header cell_center" nowrap width="250px" height="20px">
				<span style="color:white">仕入先名</span>
			</td>
			<td class="cell_header cell_center" nowrap width="80px" height="20px">
				<span style="color:white">納品日</span>
			</td>
			<td class="cell_header cell_center" nowrap width="*" height="20px">
				<span style="color:white">配送パターン</span>
			</td>
			<td class="cell_header cell_center" nowrap width="60px" height="20px">
				<span style="color:white">締時間</span>
			</td>
		</tr>
		<%For xIdx = 0 To ubound(apstrHyojiTbl,2)%>
		<tr>
			<td class="cell_field cell_left" height="20px" NOWRAP>
				<% = cfSetSpace(apstrHyojiTbl(0, xIdx)) %>
			</td>
			<td class="cell_field cell_center" height="20px" NOWRAP>
				<% = cfSetSpace(apstrHyojiTbl(1, xIdx)) %>
			</td>
			<td class="cell_field cell_left" height="20px" NOWRAP>
				<% = cfSetSpace(apstrHyojiTbl(2, xIdx)) %>
			</td>
			<td class="cell_field cell_center" height="20px" NOWRAP>
				<% = cfSetSpace(apstrHyojiTbl(3, xIdx)) %>
			</td>
		</tr>
		<%Next%>
		</table>
		<p>	
	</td>
</tr>
</table>
<script Language="JavaScript">
<!--
	asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
	asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
	$("#hidUpdateMsgFlg").val(0);
	$("#divUpdate").show();	
//-->
</script>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorChkHTML_PC()
'************************************************************************
'*  関数名　　: Sub asErrorChkHTML() 
'*  版数　　　: 001
'*  機能概要　: 金額桁数・数量にマイナスがあった時のHTML文作成
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴　: Rev 12.10.22 新規作成 by tamura
'*            : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'************************************************************************
	Dim xIdx
	Dim xMsg

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= TH_CSS %>">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_CSS_THF410 %>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<body>
<table width="100%" height="90%" align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td NOWRAP align="left" valign="top">
		<span  class="forMessage">
			<%For xIdx = 0 To ubound(apstrErrorTbl,2)%>
				<%
				if apstrErrorTbl(0,xIdx) = 1 then
					xMsg = "発注数量がマイナスです。"
				else
					xMsg = "金額桁数が8桁以上です。"
				end if
				%>
			<br>・<%=apstrErrorTbl(2,xIdx)%>&nbsp;[食材CD：<%=apstrErrorTbl(1,xIdx)%>]の<%=xMsg%>
			<%next%>
		</span>
	</td>
</tr>
</table>
<script Language="JavaScript">
<!--
	asjSetImgMathYosokuDisplay(1);  // 発注予測実行ボタン
	asjSetImgMathResultDisplay(1);	// 予測結果表示ボタン
	asjSetImgUpdateDisplay(1);		// 更新ボタン
	$("#selPage").prop("disabled", false);
	$("#btnSearchCopyDestPrev").show();
	$("#btnSearchCopyDestNext").show();
	$("#hidUpdateMsgFlg").val(1);
	$("#divUpdate").show();	
	$("#divMeisai").show();	
	// Wait画像非表示
	$("#Ajax_divWait").hide();	
//-->
</script>
</body>
</html>
<%
End Sub
%>

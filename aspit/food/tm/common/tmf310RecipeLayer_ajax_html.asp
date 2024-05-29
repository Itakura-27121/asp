<!-- tmf310RecipeLayer_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: tmf310RecipeLayer_ajax_html.asp
'*  機能概要	: メニューレシピ設定レイヤhtml
'*  備考		: ★★tmf310より作成★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************

Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD       = 120
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODNM       = 200
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_AMOUNT       = 75
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_COOK_TANNI   = 40
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_TANKA        = 60
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_MONEY        = 70
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_CALORIE      = 70
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_HACCHU       = 30
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE       = 70

Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_REGISTAMOUNT = 75
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_ZAIKO_TANNI  = 60
Const P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_GENKA        = 70

Const P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_NAME             = 0 'M_ﾚｼﾋﾟ食材_直接入力用.食材名称
Const P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_COUNT            = 1 'M_ﾚｼﾋﾟ食材_直接入力用.ﾚｼﾋﾟ登録数使用数量
Const P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_TANI             = 2 'M_ﾚｼﾋﾟ食材_直接入力用.調理単位CD
Const P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_RECIPE_KBN       = 3 'M_ﾚｼﾋﾟ食材_直接入力用.ﾚｼﾋﾟ区分
Const P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_RECIPE_TOROKURYO = 4 'M_ﾚｼﾋﾟ食材_直接入力用.ﾚｼﾋﾟ登録数

Const P_CON_TMF310_LAYER_COL_TANI_CODE = 0
Const P_CON_TMF310_LAYER_COL_TANI_NAME = 1

'編集可否ﾌﾗｸﾞ
Dim apRecipeHtml_IsEditable


Sub asTMF310LayerMeisaiMenuRecipeHtml
'************************************************************************
'*	ファイル名	: Sub asTMF310LayerMeisaiMenuRecipeHtml
'*	版数		: 001
'*	機能概要	: レシピ設定画面表示
'*	備考		: ★★tmf310より移動★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 [M_ﾚｼﾋﾟ食材_直接入力用]に[ﾚｼﾋﾟ登録数]追加 by 吉村
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xNewStartDate					'新開始日
	Dim xCommonRecipeTorokuryo 			'共通レシピ登録量
	Dim xNewRecipeTorokuryo 			'新レシピ登録量
	Dim xMenuKubunName
	Dim xWidth
	Dim xNewRecipeDisp					'新レシピ表示(半製品レシピで店舗単位の場合新レシピ非表示)
	Dim xYoyakubiEndDay
	Dim xYoyakubiEndDayChkDate
	Dim xChkMenuGenkaKoshinFlgSyokiDisp	'更新ボタン横チェックボックス表示するかの判断 (業態ﾒﾆｭｰで、業態/店舗が初期表示の時非表示となる)

    On Error Resume Next

	'編集可否判断
	apRecipeHtml_IsEditable = True
	If apReferenceFlg = 1 Then
		apRecipeHtml_IsEditable = False
	End If
	
	if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then
	'■■■ﾒﾆｭｰﾚｼﾋﾟ■■■
		If xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_YOYAKUBI,0) <> "9999/99/99" Then
			xNewStartDate = xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_YOYAKUBI,0)
		Else
			xNewStartDate = apstrSysDate
		End If
	else
	'■■■半製品ﾚｼﾋﾟ■■■
		If xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_NEW_KAISIBI,0) <> "9999/99/99" Then
			xNewStartDate = xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_NEW_KAISIBI,0)
		Else
			xNewStartDate = apstrSysDate
		End If
		if apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO Then
			xNewRecipeDisp = "display:none;"
		end if
	end if

	If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
		xMenuKubunName = "メニュー情報"
		xWidth = 950
		if apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU and apintDefaultRecipeSetteiTani = P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO and apintDefaultRecipeSetteiTani = P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI then
			xChkMenuGenkaKoshinFlgSyokiDisp = "display:none;"
		end if
	Else
		if apRecipeHtml_IsEditable then
			xWidth = 1100
		else
			xWidth = 1000
		end if
		xMenuKubunName = "半製品情報"
		If xCommonRecipeCnt > 0 Then
			xCommonRecipeTorokuryo = xCommonRecipeTbl(P_CON_TMF310_LAYER_RECIPE_TOROKURYO,0)
		ElseIf apCookProcessTableUseFlg Then '『その他使用食材使用区分』が1:使用するの場合、その他使用食材レコードも確認する
            If apCommonOtherShokuzaiTbl.RecordCnt > 0 Then
                xCommonRecipeTorokuryo = apCommonOtherShokuzaiTbl.RecordTbl(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_RECIPE_TOROKURYO,0)
            Else
                xCommonRecipeTorokuryo = 1
            END If
        Else
            xCommonRecipeTorokuryo = 1
		End If
		If xNewRecipeCnt > 0 Then
			xNewRecipeTorokuryo = xNewRecipeTbl(P_CON_TMF310_LAYER_RECIPE_TOROKURYO,0)
		ElseIf apCookProcessTableUseFlg Then
            If apNewOtherShokuzaiTbl.RecordCnt > 0 Then
                xNewRecipeTorokuryo = apNewOtherShokuzaiTbl.RecordTbl(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_RECIPE_TOROKURYO,0)
            Else
                xNewRecipeTorokuryo = 1
            END If
        Else
            xNewRecipeTorokuryo = 1
		End If
	End If
	
	xYoyakubiEndDay = DateAdd("d",180,left(cfSetDatetime(),10))
	xYoyakubiEndDayChkDate = replace(xYoyakubiEndDay,"/","")

%>
<form name="frmRecipeSettei">

<div id="divTMF310LayerMenuRecipeMeisai" style="width:<%=xWidth%>px;">
		
	<%'***** ヘッダ部 *****%>
	<table width="100%">
		<tr>
			<td class="cell_right">
			<%
			If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
				Select Case apintZeiHyojiKbn
					Case 1
						Response.Write("※売価・原価・単価・金額は税込で表示されています。")
					Case 2
						Response.Write("※売価・原価・単価・金額は税抜で表示されています。")
					Case Else
						Response.Write("&nbsp;")
				End Select
			Else
				Select Case apintZeiHyojiKbn
					Case 1
						Response.Write("※単価・金額は税込で表示されています。")
					Case 2
						Response.Write("※単価・金額は税抜で表示されています。")
					Case Else
						Response.Write("&nbsp;")
				End Select
			End If
			%>
			</td>
		</tr>
	</table>
	<table width="100%" class="tbl_radius tbl_shadow cell_noborder">
		<tr>
			<td class="cell_left" width="50%">
				<%
				If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then
					If apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU Then
						Response.Write("業態名：" & apstrSelGyotaiTenpoNm)
					Else
						Response.Write("店舗名：" & apstrSelGyotaiTenpoNm)
					End If
				Else
					If apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO Then
						Response.Write("&nbsp;")
					Else
						Response.Write("店舗名：" & apstrSelGyotaiTenpoNm)
					End If
				End If
				%>
			</td>
			<td class="cell_right" width="50%">
				<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then%>
				<table class="cell_right">
					<tr>
						<td class="cell_right" style="padding-left:290px;">
							レシピ設定単位&nbsp;
						</td>
						<td>
							<select id="selTMF310LayerRecipeSetteiTani" name="selRecipeSetteiTani" onchange="asTMF310LayerRecipeDispChangeSetteiTani();">
								<%If apMenuSiyoFlg = P_CON_TMF310_LAYER_GYOTAIMENU Then%>
								<option value="<%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI%>" <%if CLng(apintDefaultRecipeSetteiTani) = P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI then%>selected<%end if%>>業態</option>
								<option value="<%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO%>" <%if CLng(apintDefaultRecipeSetteiTani) = P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO then%>selected<%end if%>>業態/店舗</option>
								<%Else%>
								<option value="<%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO%>" <%if CLng(apintDefaultRecipeSetteiTani) = P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO then%>selected<%end if%>>業態/店舗</option>
								<option value="<%=P_CON_TMF310_LAYER_RECIPEKBN_TENPO%>" <%if CLng(apintDefaultRecipeSetteiTani) = P_CON_TMF310_LAYER_RECIPEKBN_TENPO then%>selected<%end if%>>店舗</option>
								<%End If%>
							</select>
						</td>
					</tr>
				</table>
				<%Else%>
				&nbsp;
				<%End If%>
			</td>
		</tr>
	</table>

	<%'***** メニュー情報部 *****%>
	<div class="TMF310LayerLargeSegmentBlock" style="width:100%">
		<div class="TMF310LayerLargeSegmentTitleHeader" style="width:99%">
			<table width="100%">
			<tbody>
			<tr>
				<td class="cell_left">
					<%=xMenuKubunName%>
				</td>
				<td class="cell_right">
					<img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" id="idTMF310LayerMenuHeader" class="img_button img_right" width="20px" height="20px" alt="<%=xMenuKubunName%>の表示切替">
				</td>
			</tr>
			</tbody>
			</table>
		</div>
		<div class="TMF310LayerLargeSegmentMeisai" style="width:100%" id="divTMF310LayerMenuInfo">
			<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then%>
			<table width="650px">
			<tr>
				<td style="width:18%" class="common_search_cell_header">メニューコード</td>
				<td style="width:33%" class="cell_field_odd">
			    	<%=apstrMenuCd%>
				</td>
				<td style="width:18%" class="common_search_cell_header">新メニュー開始日</td>
				<td style="width:33%" class="cell_field_odd">
					<%if xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_YOYAKUBI,0) <> "9999/99/99" then%>
			    		<%=xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_YOYAKUBI,0)%>
			    	<%else%>
			    		&nbsp;
			    	<%end if%>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">メニュー名称</td>
				<td class="cell_field_odd">
			    	<%=xMenuTbl(P_CON_TMF310_LAYER_MENU_MEISYO,0)%>
				</td>
				<td class="common_search_cell_header">新メニュー名称</td>
				<td class="cell_field_odd">
			    	<%=xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_MEISYO,0)%>
				</td>
			</tr>	    
			<tr>
				<td class="common_search_cell_header">売価</td>
				<td class="cell_field_odd">
			    	<%=afCommaEdit(xMenuTbl(P_CON_TMF310_LAYER_MENU_BAIKA,0))%>
				</td>
				<td class="common_search_cell_header">新売価</td>
				<td class="cell_field_odd">
			    	<%=afCommaEdit(xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_BAIKA,0))%>
				</td>
			</tr>	    
			<tr>
				<td class="common_search_cell_header">
					<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka_Gokei')" >原価</span>
					<img src="<%= G_CON_IMG_ICON_CONSTRUCTION %>" class="img_button" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka')" >
				</td>
				<td class="cell_field_odd">
			    	<%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_TMF310_LAYER_MENU_GENKA,0), 2))%>
				</td>
				<td class="common_search_cell_header">新原価</td>
				<td class="cell_field_odd">
			    	<%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_GENKA,0), 2))%>
				</td>
			</tr>	    
			<tr>
				<td class="common_search_cell_header">原価率</td>
				<td class="cell_field_odd">
			    	<%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_TMF310_LAYER_MENU_GENKARITU,0),2))%>
				</td>
				<td class="common_search_cell_header">新原価率</td>
				<td class="cell_field_odd">
			    	<%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_TMF310_LAYER_MENU_NEW_GENKARITU,0),2))%>
				</td>
			</tr>	
			</table>
			<%Else%>
			<table width="650px">
			<tr>
				<td style="width:18%" class="common_search_cell_header">食材コード</td>
				<td style="width:33%" class="cell_field_odd">
			    	<%=apstrMenuCd%>
				</td>
				<td style="width:18%" class="common_search_cell_header">新開始日</td>
				<td style="width:33%" class="cell_field_odd">
					<%if xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_NEW_KAISIBI,0) <> "9999/99/99" then%>
			    		<%=xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_NEW_KAISIBI,0)%>
			    	<%else%>
			    		&nbsp;
			    	<%end if%>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header" rowspan="2">食材名称</td>
				<td class="cell_field_odd" rowspan="2">
			    	<%=xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_MEISYO,0)%>
				</td>		
				<td class="common_search_cell_header">原価</td>
				<td class="cell_field_odd">
			    	<%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_GENKA,0),2))%>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">新原価</td>
				<td class="cell_field_odd">
					<%=afCommaEdit(cfRoundFormatNumber(xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_NEW_GENKA,0),2))%>
				</td>
			</tr>
			</table>
			<%End If%>
		</div>
	</div>
		
		
	<%'***** 共通レシピ情報部 *****%>
	<div class="TMF310LayerLargeSegmentBlock" style="width:100%">
		<div class="TMF310LayerLargeSegmentTitleHeader" style="width:99%">
			<table width="100%">
			<tbody>
			<tr>
				<td class="cell_left">
					共通レシピ情報
				</td>
				<td class="cell_right">
					<img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" id="idTMF310LayerCommonRecipeHeader" class="img_button img_right" width="20px" height="20px" alt="共通レシピ情報の表示切替">
				</td>
			</tr>
			</tbody>
			</table>
		</div>
			
		<div class="TMF310LayerLargeSegmentMeisai" style="width:100%" id="divTMF310LayerCommonRecipe">
				
			<table>
			<tr>
				<td>
					<table align="center" class="cell_noborder">
					<tr>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD)%>" class="common_search_cell_header cell_center">食材コード</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODNM)%>" class="common_search_cell_header cell_center">食材名称【規格】</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_AMOUNT)%>" class="common_search_cell_header cell_center">使用数量</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_COOK_TANNI)%>" class="common_search_cell_header cell_center">調理<br>単位</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_TANKA)%>" class="common_search_cell_header cell_center">単価</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_MONEY)%>" class="common_search_cell_header cell_center">
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Money')" >金額</span>
						</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_CALORIE)%>" class="common_search_cell_header cell_center">ｶﾛﾘｰ</td>
						<%If apRecipeHtml_IsEditable then%>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_HACCHU)%>" class="common_search_cell_header cell_center">発注<br>制御</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE)%>" class="common_search_cell_header cell_center">
							<img src="<%=P_CON_TMF310_LAYER_IMG_BTN_ALLDELETE%>" id="imgTMF310LayerCommonRecipeSyokuzaiAllDelete" 
								 class="img_button img_right referenceClass" height="100%">
						</td>
						<%End If%>
					</tr>
					</table>
					<div id="divTMF310LayerCommonRecipeDetail">
						<%call asTMF310LayerRecipeDetailHtml(xCommonRecipeTbl,P_CON_TMF310_LAYER_RECIPE_COMMON,xCommonRecipeCnt)%>
					</div>
				</td>
				<td width="5px">
					&nbsp;
				</td>
				<td style="vertical-align:bottom;">
					<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
					<table class="RecipeMeisai" style="width:250px;">
					<tr>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_REGISTAMOUNT)%>" class="common_search_cell_header cell_center">レシピ<br>登録量</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_ZAIKO_TANNI)%>" class="common_search_cell_header cell_center">在庫<br>管理単位</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_GENKA)%>" class="common_search_cell_header cell_center">原価</td>
					</tr>
					<tr>
						<td class="cell_field_odd cell_center">
							<%If apRecipeHtml_IsEditable then%>
								<input type="text" id="hidTMF310LayerCommonRecipeTorokuryo" name="hidCommonRecipeTorokuryo" value="<%=cfRoundFormatNumber(xCommonRecipeTorokuryo,3)%>" onBlur="asTMF310LayerMathTotalKingaku(0,1)" style="width:100%; text-align:right;ime-mode:disabled;" maxlength="10" onchange="$('#hidTMF310LayerInputMeisaiModify').val('true');">
							<%else%>
								<%=cfRoundFormatNumber(xCommonRecipeTorokuryo,3)%>
								<input type="hidden" id="hidTMF310LayerCommonRecipeTorokuryo" name="hidCommonRecipeTorokuryo" value="<%=cfRoundFormatNumber(xCommonRecipeTorokuryo,3)%>">
							<%end if%>
						</td>
						<td class="cell_field_odd cell_center">
							<%=xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_ZAIKOKANRITANI,0)%>
						</td>
						<td class="cell_field_odd cell_right" style="word-break:break-all;">
							<span id="spanTMF310LayerCommonRecipeTorokuryoGenka">&nbsp;</span>
						</td>
					</tr>
					</table>
					<%Else%>
					&nbsp;
					<%End If%>
				</td>
			</tr>
            <%Call asTMF310LayerOtherShokuzaiCreateHtml(apCommonOtherShokuzaiTbl.RecordTbl, P_CON_TMF310_LAYER_RECIPE_COMMON, apCommonOtherShokuzaiTbl.RecordCnt) %>
            </table>
		</div>
	</div>
		
		
	<%'***** 新レシピ情報部 *****%>
	<div class="TMF310LayerLargeSegmentBlock" style="width:100%;<%=xNewRecipeDisp%>">
		<div class="TMF310LayerLargeSegmentTitleHeader" style="width:99%">
			<table width="100%">
			<tbody>
			<tr>
				<td class="cell_left">
					新レシピ情報
				</td>
				<td class="cell_right">
					<img src="<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>" id="idTMF310LayerNewRecipeHeader" class="img_button img_right" width="20px" height="20px" alt="新レシピ情報の表示切替">
				</td>
			</tr>
			</tbody>
			</table>
		</div>
			
		<div class="TMF310LayerLargeSegmentMeisai" style="width:100%" id="divTMF310LayerNewRecipe">
			<%If apRecipeHtml_IsEditable Then%>
			<table>
			<tr>
				<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD)%>" class="cell_left">
					<div id="divTMF310LayerCommonRecipeCopy"><span class="TMF310LayerLinkClass referenceClass" id="spanTMF310LayerCommonRecipeCopy" style="width:120px;"> 共通レシピを複写</span></div>
				</td>
				<td class="cell_left">&nbsp;</td>
				<td class="cell_left">&nbsp;</td>
			</tr>
			<tr>
				<td class="common_search_cell_header cell_center">
					新開始日
				</td>
				<td class="cell_field_odd cell_left">
					<input type="text" id="selTMF310LayerNewStartYear" class="txtNum4" maxlength="4" onchange="afTMF310LayerGetYoubiRecipeSetteiDisp();$('#hidTMF310LayerInputMeisaiModify').val('true');" value="<%=CLng(Left(xNewStartDate,4))%>">
					年&nbsp;
					<select name="selNewStartMonth" id="selTMF310LayerNewStartMonth" size="1" class="selNum2" onchange="afTMF310LayerGetYoubiRecipeSetteiDisp();$('#hidTMF310LayerInputMeisaiModify').val('true');" value="<%=CLng(Left(apstrKiten,4))%>">
					    <%For xIdx = 1 To 12%>
						<option value='<% = cfZeroFmt(xIdx,2) %>' <%If xIdx = CLng(Mid(xNewStartDate,6,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
					    <%Next%>		
					</select>&nbsp;月&nbsp;
					<select name="selNewStartDay" id="selTMF310LayerNewStartDay" size="1" class="selNum2" onchange="afTMF310LayerGetYoubiRecipeSetteiDisp();$('#hidTMF310LayerInputMeisaiModify').val('true');" value="<%=CLng(Left(apstrKiten,4))%>">
					    <%For xIdx = 1 To 31%>
						<option value='<% = cfZeroFmt(xIdx,2) %>' <%If xIdx = CLng(Right(xNewStartDate,2)) Then Response.Write("selected") End If%>><%=xIdx%></option>
					    <%Next%>
					</select>&nbsp;日&nbsp;
					<span id='YoubiTMF310LayerRecipeSettei'></span>&nbsp;&nbsp;
					<img id="idTMF310LayerNewStartCalender" src="<%=G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" onclick="asTMF310LayerOnclickCalender('<%= CLng(Left(xNewStartDate,4)) - URIAGE_YEARRANGE_INPUT %>','<%=xYoyakubiEndDay%>',document.body.scrollTop+this.getBoundingClientRect().top,document.body.scrollLeft+this.getBoundingClientRect().left);">
				</td>
				<td class="cell_left">
					<span style="color:red">&nbsp;※新開始日は<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then%>メニューマスタの新開始日<%Else%>企業食材マスタの新半製品開始日<%End If%>と連動しています</span>
				</td>
			</tr>
			</table>
			<%End If%>
				
				
			<table>
			<tr>
				<td>
					<table align="center" class="cell_noborder">
					<tr>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD)%>" class="common_search_cell_header cell_center">食材コード</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODNM)%>" class="common_search_cell_header cell_center">食材名称【規格】</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_AMOUNT)%>" class="common_search_cell_header cell_center">使用数量</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_COOK_TANNI)%>" class="common_search_cell_header cell_center">調理<br>単位</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_TANKA)%>" class="common_search_cell_header cell_center">単価</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_MONEY)%>" class="common_search_cell_header cell_center">
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Money')" >金額</span>
						</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_CALORIE)%>" class="common_search_cell_header cell_center">ｶﾛﾘｰ</td>
						<%If apRecipeHtml_IsEditable then%>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_HACCHU)%>" class="common_search_cell_header cell_center">発注<br>制御</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE)%>" class="common_search_cell_header cell_center">
							<img src="<%=P_CON_TMF310_LAYER_IMG_BTN_ALLDELETE%>" id="imgTMF310LayerNewRecipeSyokuzaiAllDelete" 
								 class="img_button img_right referenceClass" height="100%">
						</td>
						<%End If%>
					</tr>
					</table>
						
					<div id="divTMF310LayerNewRecipeDetail">
						<%call asTMF310LayerRecipeDetailHtml(xNewRecipeTbl,P_CON_TMF310_LAYER_RECIPE_NEW,xNewRecipeCnt)%>
					</div>
					
				</td>
				<td width="5px">
					&nbsp;
				</td>
				<td style="vertical-align:bottom;">
					<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
					<table class="RecipeMeisai" style="width:250px;">
					<tr>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_REGISTAMOUNT)%>" class="common_search_cell_header cell_center">レシピ<br>登録量</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_ZAIKO_TANNI)%>" class="common_search_cell_header cell_center">在庫<br>管理単位</td>
						<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_GENKA)%>" class="common_search_cell_header cell_center">原価</td>
					</tr>
					<tr>
						<td class="cell_field_odd cell_center">
							<%If apRecipeHtml_IsEditable then%>
								<input type="text" id="hidTMF310LayerNewRecipeTorokuryo" name="hidNewRecipeTorokuryo" style="width:100%; text-align:right;ime-mode:disabled;" maxlength="10" value="<%=cfRoundFormatNumber(xNewRecipeTorokuryo,3)%>" onBlur="asTMF310LayerMathTotalKingaku(2,1)" onchange="$('#hidTMF310LayerInputMeisaiModify').val('true');">
							<%else%>
								<%=cfRoundFormatNumber(xNewRecipeTorokuryo,3)%>
								<input type="hidden" id="hidTMF310LayerNewRecipeTorokuryo" name="hidNewRecipeTorokuryo" value="<%=cfRoundFormatNumber(xNewRecipeTorokuryo,3)%>">
							<%end if%>
						</td>
						<td class="cell_field_odd cell_center">
							<%=xMenuTbl(P_CON_TMF310_LAYER_HANSEIHIN_ZAIKOKANRITANI,0)%>
						</td>
						<td class="cell_field_odd cell_right" style="word-break:break-all;">
							<span id="spanTMF310LayerNewRecipeTorokuryoGenka">&nbsp;</span>
						</td>
					</tr>
					</table>
					<%Else%>
					&nbsp;
					<%End If%>
				</td>
			</tr>
            <%Call asTMF310LayerOtherShokuzaiCreateHtml(apNewOtherShokuzaiTbl.RecordTbl, P_CON_TMF310_LAYER_RECIPE_NEW, apNewOtherShokuzaiTbl.RecordCnt) %>
			</table>
		</div>
	</div>
	
	<input type="hidden" id="hidTMF310LayerMenuPhase"                 name="hidMenuPhase"                 value="<%=apTMF310LayerintRecipePhase%>">
	<input type="hidden" id="hidTMF310LayerSelMenuCd"                 name="hidSelMenuCd"                 value="<%=apstrMenuCd%>">
	<input type="hidden" id="hidTMF310LayerDefRecipeTani"             name="hidDefRecipeTani"             value="<%=apintDefaultRecipeSetteiTani%>">
	<input type="hidden" id="hidTMF310LayerMenuSiyoFlg"               name="hidMenuSiyoFlg"               value="<%=apMenuSiyoFlg%>">
	<input type="hidden" id="hidTMF310LayerActiveRecipeTani"          name="hidActiveRecipeTani"          value="<%=apintDefaultRecipeSetteiTani%>">
	<input type="hidden" id="hidTMF310LayerActiveFirstSecondKbn"      name="hidActiveFirstSecondKbn"      value="1">
	<input type="hidden" id="hidTMF310LayerHanseihinRecipeTani"       name="hidHanseihinRecipeTani"       value="<%=apintHanseihinRecipeTani%>">
	<input type="hidden" id="hidTMF310LayerKaisibi"                   name="hidKaisibi"                   value="<%=apstrKaisibi%>">
	<input type="hidden" id="hidTMF310LayerSyuryobi"                  name="hidSyuryobi"                  value="<%=apstrSyoryobi%>">
	<input type="hidden" id="hidTMF310LayerYoyakubiEndDay"            name="hidYoyakubiEndDay"            value="<%=xYoyakubiEndDayChkDate%>">
	<input type="hidden" id="hidTMF310LayerInputMeisaiModify"		   name="hidInputMeisaiModify"		   value="false" />
	<input type="hidden" id="hidTMF310LayerMTaniSelectHtml"		      name="hidTMF310LayerMTaniSelectHtml"value="<%cwStr(apMTaniSelectHtml) %>" />
	<input type="hidden" id="hidTMF310LayerStrSyoriTime"		      name="hidTMF310LayerStrSyoriTime"   value="<%cwStr(apStrSyoriTime) %>" />
	<div id="divTMF310LayerTanituSyokuzaiSearch" style="display:none;"></div>
		
		
	<%'***** フッタ部 *****%>	
	<div id="divTMF310LayerUpdControl" style="width:100%;" class="referenceClass">
		<%If apRecipeHtml_IsEditable then%>
			<table width="100%" class="tbl_radius tbl_shadow cell_noborder">
			<tr>
				<td width="*" class="cell_right">
					<div id="divTMF310LayerChkMenuGenkaKoshinFlg" style="<%=xChkMenuGenkaKoshinFlgSyokiDisp%>">
					<%If (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU) or (apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN and apintHanseihinRecipeTani = P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO) Then%>
						<label for="chkMenuGenkaKoshinFlg">
							<input type="checkbox" class="Search_Condition_rdo_Code" name="chkMenuGenkaKoshinFlg" <%=apChkMenuGenkaKoshinFlg%>
                                id="chkTMF310LayerMenuGenkaKoshinFlg"
                                 onclick="$('#hidTMF310LayerInputMeisaiModify').val('true');">
							レシピ設定により<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU Then%>メニュー<%ELSE%>半製品<%End If%>原価を更新</label>
					<%else%>
						&nbsp;
					<%end if%>
					</div>
				</td>
				<td width="90px">
	    			<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" id="imgTMF310LayerRecipeSyokuzaiKoshin" alt="更新" class="img_right img_button">
				</td>
			</tr>
			</table>
		<%end if%>
	</div>
		
</div>

</form>
<%
	
end sub

Sub asTMF310LayerRecipeDetailHtml(byval xTbl,byval xNewOldKbn,byval xRecipeCnt)
'************************************************************************
'*	ファイル名	: Sub asTMF310LayerRecipeDetailHtml
'*	版数		: 001
'*	機能概要	: レシピ情報表示詳細
'*	備考		:
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
	Dim xIdx
	Dim xActiveRecipeCnt
	Dim xNewOldDisp
	Dim xParamDisp

	Dim xFirstRecipeCnt
	Dim xSecondRecipeCnt
	Dim xActiveFirstSecondKbn	'1:第一レシピ 2:第二レシピ
	Dim xSecondRecipeDataFlg
	Dim xMeisaiTuikabuMongon

	Dim xkeyBreakRecipeKbn
	Dim xMeisaiClass			'明細行のクラス
	
	if xNewOldKbn = P_CON_TMF310_LAYER_RECIPE_COMMON then
		xNewOldDisp = "Common"
	else
		xNewOldDisp = "New"
	end if
	
	xParamDisp = xNewOldDisp & "First"
		
	xActiveRecipeCnt = 0
	xFirstRecipeCnt = 0
	xSecondRecipeCnt = 0
	xSecondRecipeDataFlg = false
	xActiveFirstSecondKbn = 1
	
	
	'合計行の横幅をセット
	Dim xTotalWidth1
	Dim xTotalWidth2
	Dim xTotalWidth3
	Dim xTotalWidth4
	
	xTotalWidth1 = P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD+P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODNM+P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_AMOUNT+P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_COOK_TANNI+P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_TANKA+36
	If apRecipeHtml_IsEditable = false Then
		xTotalWidth1 = xTotalWidth1 + 4
	end if
	xTotalWidth2 = P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_MONEY
	xTotalWidth3 = P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_CALORIE
	xTotalWidth4 = P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_HACCHU+P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE+8
	
	
	xMeisaiTuikabuMongon = "※Enterキー押下で、食材が検索されます。"
	
	xkeyBreakRecipeKbn = apintDefaultRecipeSetteiTani
%>
	<%if xRecipeCnt > 0 then%>
		<%for xIdx=0 to ubound(xTbl,2)%>
			<%if CLng(xTbl(P_CON_TMF310_LAYER_RECIPE_RECIPEKBN,xIdx)) <> CLng(xkeyBreakRecipeKbn) then%>
			<%'■■■レシピ区分判断 第二レシピ■■■%>
				<%if xSecondRecipeCnt = 0 then%>
				<%'■■■第二レシピ 初め■■■
					xFirstRecipeCnt = xActiveRecipeCnt
					xParamDisp = xNewOldDisp & "Second"
					xActiveRecipeCnt = 0
					xSecondRecipeDataFlg = true
					xActiveFirstSecondKbn = 2
					xkeyBreakRecipeKbn = xTbl(P_CON_TMF310_LAYER_RECIPE_RECIPEKBN,xIdx)
					
					if xFirstRecipeCnt = 0 then
					'●●●●●第一レシピなし 追加用枠組みだけ作成●●●●●%>
						<div id="divTMF310Layer<%=xNewOldDisp%>FirstRecipe">
							<div id="divTMF310Layer<%=xNewOldDisp%>FirstRecipeMeisai">
					<%end if
					'●●●●●第一レシピ合計行（始）●●●●●%>
							</div><%'明細（追加部終了）%>
						<%If apRecipeHtml_IsEditable Then%>
							<div id="divTMF310Layer<%=xNewOldDisp%>FirstSummary" class="referenceClass">
							<br>
							<table width="100%" align="center">
							<tr>
								<td class="cell_field_odd" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD%>px">
							    	<input type="text" value="" style="width:100%; text-align:right;" id="hidTMF310Layer<%=xNewOldDisp%>FirstSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asTMF310LayerEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,1);">
								</td>
								<td class="cell_field_odd" width="*">
					    			<span style="color:red"><%=xMeisaiTuikabuMongon%></span>
								</td>
								<td class="cell_field_odd cell_center" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE%>px">
							    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asTMF310LayerOpenSyokuzaiSubWin(<%=xNewOldKbn%>,1);">
								</td>
							</tr>
							</table>
							</div>	<%'summary div 終了%>
						<%End If%>
						<table width="100%" class="cell_noborder">
						<tr>
							<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
								<img src="<%= G_CON_IMG_ICON_CONSTRUCTION %>" class="img_button" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Gokei')" >
								<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
									合計
								<%Else%>
									<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka_Gokei')" >合計</span>
								<%End If%>
							</td>
							<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
						    	<span id="spanTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalKingaku">&nbsp;</span>
						    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalKingaku" value="0">
							</td>
							<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
						    	<span id="spanTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalCalory">&nbsp;</span>
						    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalCalory" value="0">
							</td>
							<%If apRecipeHtml_IsEditable Then%>
							<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
						    	&nbsp;
							</td>
							<%end if%>
						</tr>
						</table>
					</div><%'First終了div%>
					<%'●●●●●第一レシピ合計行（終）●●●●●%>
				<%end if%>		
			<%end if%>			
			<%if xActiveRecipeCnt = 0 then%>
				<div id="divTMF310Layer<%=xParamDisp%>Recipe" <%if CLng(xTbl(P_CON_TMF310_LAYER_RECIPE_RECIPEKBN,xIdx)) <> CLng(apintDefaultRecipeSetteiTani) then%>style="display:none;"<%end if%>>
					<div id="divTMF310Layer<%=xParamDisp%>RecipeMeisai">
			<%end if%>						
			<%
				if CLng(xTbl(P_CON_TMF310_LAYER_RECIPE_TENPOMISYOKUZAIFLG,xIdx)) = 1 then
					xMeisaiClass = "cell_TMF310LayerTenpoMisetteiSyokuzai"
				else
					xMeisaiClass = "cell_field_odd"
				end if
			%>
					<div id="divTMF310Layer<%=xParamDisp%>RecipeData<%=xActiveRecipeCnt%>">
					<table width="100%" class="cell_noborder">
					<tr>
						<%'食材ｺｰﾄﾞ%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD%>px" style="word-break:break-all;">
					    	<%=cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_SYOKUZAICD,xIdx))%>
						</td>
						<%'食材名称%>
						<td class="<%=xMeisaiClass%>" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODNM%>px" style="word-break:break-all;">
							<%if cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_KIKAKU,xIdx)) = "" then%>
								<%=cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_SYOKUZAINM,xIdx))%>
							<%else%>
					    		<%=cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_SYOKUZAINM,xIdx)) & " 【" & cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_KIKAKU,xIdx)) & "】"%>
					    	<%end if%>
						</td>
						<%'使用数量%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_AMOUNT%>px">
							<%If apRecipeHtml_IsEditable Then%>
					    	<input type="text" id="txtTMF310Layer<%=xParamDisp%>RecipeSuryo<%=xActiveRecipeCnt%>" name="txt<%=xParamDisp%>RecipeSuryo<%=xActiveRecipeCnt%>" value="<%=ccur(xTbl(P_CON_TMF310_LAYER_RECIPE_SIYOSURYO,xIdx))%>" style="width:100%;text-align:right;ime-mode:disabled;" maxlength="10" onBlur="asTMF310LayerMathKingaku(<%=xActiveRecipeCnt%>,<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>)" onchange="$('#hidTMF310LayerInputMeisaiModify').val('true');">
					    	<%Else%>
					    	<%=CCur(xTbl(P_CON_TMF310_LAYER_RECIPE_SIYOSURYO,xIdx))%>
					    	<%End If%>
						</td>
						<%'単位%>
						<td class="<%=xMeisaiClass%> cell_center" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_COOK_TANNI%>px" style="word-break:break-all;">
					    	<%=CStr(xTbl(P_CON_TMF310_LAYER_RECIPE_TANINM,xIdx))%>
						</td>
						<%'単価%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_TANKA%>px" style="word-break:break-all;">
					    	<%=afCommaEdit(cfRoundFormatNumber(CCur(xTbl(P_CON_TMF310_LAYER_RECIPE_TANKA,xIdx)),2))%>
						</td>
						<%'金額%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_MONEY%>px" style="word-break:break-all;">
					    	<span id="spanTMF310Layer<%=xParamDisp%>RecipeKingaku<%=xActiveRecipeCnt%>">
					    		<%=afCommaEdit(cfRoundFormatNumber(CCur(xTbl(P_CON_TMF310_LAYER_RECIPE_KINGAKU,xIdx)),2))%>
					    	</span>
						</td>
						<%'ｶﾛﾘｰ%>
						<td class="<%=xMeisaiClass%> cell_right" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_CALORIE%>px" style="word-break:break-all;">
					    	<span id="spanTMF310Layer<%=xParamDisp%>RecipeSumCalory<%=xActiveRecipeCnt%>">
					    		<%=afCommaEdit(cfRoundFormatNumber(CCur(xTbl(P_CON_TMF310_LAYER_RECIPE_SIYOSURYO,xIdx)) * ccur(xTbl(P_CON_TMF310_LAYER_RECIPE_CALORIE,xIdx)),2))%>
					    	</span>
						</td>
						<%'発注制御%>
						<%If apRecipeHtml_IsEditable Then%>
						<td class="<%=xMeisaiClass%> cell_center" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_HACCHU%>px">
					    	<input type="checkbox" id="chkTMF310Layer<%=xParamDisp%>RecipeHattyuCtrl<%=xActiveRecipeCnt%>" name="chk<%=xParamDisp%>RecipeHattyuCtrl<%=xActiveRecipeCnt%>" value="<%=xParamDisp%>" onclick="$('#hidTMF310LayerInputMeisaiModify').val('true');" <%if CLng(xTbl(P_CON_TMF310_LAYER_RECIPE_HATTYUCNTLKBN,xIdx)) = 1 then%>checked="checked"<%End If%> <%If Not apRecipeHtml_IsEditable Then%>disabled<%End If%>>
						</td>							
						<td class="<%=xMeisaiClass%> cell_center" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE%>px">
							<%If apRecipeHtml_IsEditable Then%>
							<div style="margin-left:6px;"><img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" id="imgTMF310LayerSubSearch" alt="削除" class="img_center img_button referenceClass"
								 onclick="asTMF310LayerDelSyokuzai(<%=xActiveRecipeCnt%>,<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>);" /></div>
							<%Else%>
							&nbsp;
							<%End If%>
						</td>
						<%End If%>
					</tr>
					</table>
					<div id="divTMF310Layer<%=xParamDisp%>RecipeDataHidden<%=xActiveRecipeCnt%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeSyokuzaiCd<%=xActiveRecipeCnt%>" name="hid<%=xParamDisp%>RecipeSyokuzaiCd" value="<%=cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_SYOKUZAICD,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeSyokuzaiNm<%=xActiveRecipeCnt%>" name="hid<%=xParamDisp%>RecipeSyokuzaiNm" value="<%=cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_SYOKUZAINM,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeKikaku<%=xActiveRecipeCnt%>"     name="hid<%=xParamDisp%>RecipeKikaku"     value="<%=cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_KIKAKU,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeTyoritani<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeTyoritani"  value="<%=cstr(xTbl(P_CON_TMF310_LAYER_RECIPE_TANINM,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeTanka<%=xActiveRecipeCnt%>"      name="hid<%=xParamDisp%>RecipeTanka"      value="<%=ccur(xTbl(P_CON_TMF310_LAYER_RECIPE_TANKA,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeHaikiRate<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeHaikiRate"  value="<%=ccur(xTbl(P_CON_TMF310_LAYER_RECIPE_HAIKIRATE,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeKingaku<%=xActiveRecipeCnt%>"    name="hid<%=xParamDisp%>RecipeKingaku"    value="<%=CCur(xTbl(P_CON_TMF310_LAYER_RECIPE_KINGAKU,xIdx)) %>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeCalory<%=xActiveRecipeCnt%>"     name="hid<%=xParamDisp%>RecipeCalory"     value="<%=ccur(xTbl(P_CON_TMF310_LAYER_RECIPE_CALORIE,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeSumCalory<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeSumCalory"  value="<%=ccur(xTbl(P_CON_TMF310_LAYER_RECIPE_SIYOSURYO,xIdx)) * ccur(xTbl(P_CON_TMF310_LAYER_RECIPE_CALORIE,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeHattyuKbn<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeHattyuKbn"  value="<%=CLng(xTbl(P_CON_TMF310_LAYER_RECIPE_HATTYUCNTLKBN,xIdx))%>">
						<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeSyokuzaiDelFlg<%=xActiveRecipeCnt%>"  name="hid<%=xParamDisp%>RecipeSyokuzaiDelFlg"  value="<%=CLng(xTbl(P_CON_TMF310_LAYER_RECIPE_SYOKUZAIDELFLG,xIdx))%>">
					</div>
				</div>
				<input type="hidden" id="hidTMF310Layer<%=xParamDisp%>RecipeDelFlg<%=xActiveRecipeCnt%>" name="hid<%=xParamDisp%>RecipeDelFlg" value="0">
			<%xActiveRecipeCnt = xActiveRecipeCnt + 1%>
		<%next%>
		<%if CLng(xTbl(P_CON_TMF310_LAYER_RECIPE_RECIPEKBN,ubound(xTbl,2))) <> CLng(xkeyBreakRecipeKbn) then%>
		<%'■■■レシピ区分判断 第二レシピの場合第一レシピ合計行記載■■■%>
			<%if xFirstRecipeCnt <> 0 and xActiveRecipeCnt = 0 then%>
			<%'●●●●●第一レシピ合計行（始）●●●●●%>
				</div><%'明細（追加部終了）%>
					<table width="100%" class="cell_noborder">
					<tr>
						<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
							<img src="<%= G_CON_IMG_ICON_CONSTRUCTION %>" class="img_button" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Gokei')" >
							<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
								合計
							<%Else%>
								<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka_Gokei')" >合計</span>
							<%End If%>
						</td>
						<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
					    	<span id="spanTMF310Layer<%=xParamDisp%>RecipeTotalKingaku">&nbsp;</span>
					    	<input type="hidden" id="idTMF310Layer<%=xParamDisp%>RecipeTotalKingaku" value="0">
						</td>
						<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
					    	<span id="spanTMF310Layer<%=xParamDisp%>RecipeTotalCalory">&nbsp;</span>
					    	<input type="hidden" id="idTMF310Layer<%=xParamDisp%>RecipeTotalCalory" value="0">
						</td>
						<%If apRecipeHtml_IsEditable Then%>
						<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
					    	&nbsp;
						</td>
						<%end if%>
					</tr>
					</table>
				</div><%'First終了div%>
			<%'●●●●●第一レシピ合計行（終）●●●●●%>
			<%end if%>
		<%end if%>

		<%if xActiveRecipeCnt <> 0 then%>
				</div><%'明細（追加部終了）%>
				<%If apRecipeHtml_IsEditable Then%>
				<div id="divTMF310Layer<%=xNewOldDisp%><%if xActiveFirstSecondKbn = 1 then%>First<%else%>Second<%end if%>Summary" class="referenceClass">
					<br>
					<table width="100%" align="center">
					<tr>
						<td class="cell_field_odd" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD%>px">
					    	<input type="text" value="" style="width:100%; text-align:right;" id="hidTMF310Layer<%=xNewOldDisp%><%if xActiveFirstSecondKbn = 1 then%>First<%else%>Second<%end if%>SearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asTMF310LayerEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>);">
						</td>
						<td class="cell_field_odd cell_left" width="*">
					    	<span style="color:red"><%=xMeisaiTuikabuMongon%></span>
						</td>	
						<td class="cell_field_odd cell_center referenceClass" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE%>px">
					    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asTMF310LayerOpenSyokuzaiSubWin(<%=xNewOldKbn%>,<%=xActiveFirstSecondKbn%>);">
						</td>
					</tr>
					</table>
				</div>	<%'summary div 終了%>
				<%End If%>
				<table width="100%" class="cell_noborder">
				<tr>
					<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
						<img src="<%= G_CON_IMG_ICON_CONSTRUCTION %>" class="img_button" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Gokei')" >
						<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
							合計
						<%Else%>
							<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka_Gokei')" >合計</span>
						<%End If%>
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
						<span id="spanTMF310Layer<%=xParamDisp%>RecipeTotalKingaku">&nbsp;</span>
						<input type="hidden" id="idTMF310LayerCommon<%=xParamDisp%>RecipeTotalKingaku" value="0">
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
				    	<span id="spanTMF310Layer<%=xParamDisp%>RecipeTotalCalory">&nbsp;</span>
				    	<input type="hidden" id="idTMF310Layer<%=xParamDisp%>RecipeTotalCalory" value="0">
					</td>
					<%If apRecipeHtml_IsEditable Then%>
					<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
						&nbsp;
					</td>
					<%end if%>
				</tr>
				</table>
			</div><%'終了div%>
		<%end if%>
		
		<%
		if xSecondRecipeDataFlg then
			xSecondRecipeCnt = xActiveRecipeCnt
		else
			xFirstRecipeCnt = xActiveRecipeCnt
		end if
		
		if xSecondRecipeCnt = 0 then%>
		<%'第二レシピが存在しない場合は、枠組みのみ作成%>
			<div id="divTMF310Layer<%=xNewOldDisp%>SecondRecipe" style="display:none;">
				<div id="divTMF310Layer<%=xNewOldDisp%>SecondRecipeMeisai">
				</div><%'明細（追加部終了）%>
			<%if apRecipeHtml_IsEditable then%>
				<div id="divTMF310Layer<%=xNewOldDisp%>SecondSummary" class="referenceClass">
				<br>
				<table width="100%" align="center">
				<tr>
					<td class="cell_field_odd" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD%>px">
				    	<input type="text" value="" style="width:100%; text-align:right;" id="hidTMF310Layer<%=xNewOldDisp%>SecondSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13"onkeypress="asTMF310LayerEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,2);">
					</td>
					<td class="cell_field_odd" width="*">
					   	<span style="color:red"><%=xMeisaiTuikabuMongon%></span>
					</td>
					<td class="cell_field_odd cell_center" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE%>px">
				    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asTMF310LayerOpenSyokuzaiSubWin(<%=xNewOldKbn%>,2);">
					</td>
				</tr>
				</table>
				</div>	<%'summary div 終了%>
			<%end if%>
			<table width="100%" class="cell_noborder">
			<tr>
				<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
					<img src="<%= G_CON_IMG_ICON_CONSTRUCTION %>" class="img_button" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Gokei')" >
					<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
						合計
					<%Else%>
						<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka_Gokei')" >合計</span>
					<%End If%>
				</td>
				<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
			    	<span id="spanTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalKingaku">&nbsp;</span>
			    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalKingaku" value="0">
				</td>
				<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
			    	<span id="spanTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalCalory">&nbsp;</span>
			    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalCalory" value="0">
				</td>
				<%If apRecipeHtml_IsEditable Then%>
				<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
			    	&nbsp;
				</td>
				<%end if%>
			</tr>
			</table>
		</div><%'Second終了div%>
		<%end if
	else
	'レシピデータ全くなし
%>
		<div id="divTMF310Layer<%=xNewOldDisp%>FirstRecipe">
				<div id="divTMF310Layer<%=xNewOldDisp%>FirstRecipeMeisai">
				</div><%'明細（追加部終了）%>
				<%if apRecipeHtml_IsEditable then%>
				<div id="divTMF310Layer<%=xNewOldDisp%>FirstSummary" class="referenceClass">
					<br>
					<table width="100%" align="center">
						<tr>
							<td class="cell_field_odd" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD%>px">
						    	<input type="text" value="" style="width:100%; text-align:right;" id="hidTMF310Layer<%=xNewOldDisp%>FirstSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asTMF310LayerEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,1);">
							</td>
							<td class="cell_field_odd" width="*">
					    		<span style="color:red"><%=xMeisaiTuikabuMongon%></span>
							</td>			
							<td class="cell_field_odd cell_center" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE%>px">
						    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asTMF310LayerOpenSyokuzaiSubWin(<%=xNewOldKbn%>,1);">
							</td>
						</tr>
					</table>
				</div>
				<%end if%>
				<table width="100%" class="cell_noborder">
				<tr>
					<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px">
						<img src="<%= G_CON_IMG_ICON_CONSTRUCTION %>" class="img_button" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Gokei')" >
						<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
							合計
						<%Else%>
							<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka_Gokei')" >合計</span>
						<%End If%>
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
				    	<span id="spanTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalKingaku">&nbsp;</span>
				    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalKingaku" value="0">
					</td>
					<td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px" style="word-break:break-all;">
				    	<span id="spanTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalCalory">&nbsp;</span>
				    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>FirstRecipeTotalCalory" value="0">
					</td>
					<%If apRecipeHtml_IsEditable Then%>
					<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
				    	&nbsp;
					</td>
					<%end if%>
				</tr>
				</table>
		</div>
		<div id="divTMF310Layer<%=xNewOldDisp%>SecondRecipe" style="display:none;">
			<div id="divTMF310Layer<%=xNewOldDisp%>SecondRecipeMeisai">
			</div><%'明細（追加部終了）%>
			<%if apRecipeHtml_IsEditable then%>
			<div id="divTMF310Layer<%=xNewOldDisp%>SecondSummary" class="referenceClass">
			<br>
			<table width="100%" align="center">
				<tr>
					<td class="cell_field_odd" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD%>px">
				    	<input type="text" value="" style="width:100%; text-align:right;" id="hidTMF310Layer<%=xNewOldDisp%>SecondSearchSyokuzaiCd" style="ime-mode:disabled;" maxlength="13" onkeypress="asTMF310LayerEditSyokuzaiKeyPress(event.keyCode,<%=xNewOldKbn%>,2);">
					</td>
					<td class="cell_field_odd" width="*">
					   	<span style="color:red"><%=xMeisaiTuikabuMongon%></span>
					</td>
					<td class="cell_field_odd cell_center" width="<%=P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE%>px">
				    	<input type="button" style="width:100%;" value="検索" name="searchButtun" onclick="asTMF310LayerOpenSyokuzaiSubWin(<%=xNewOldKbn%>,2);">
					</td>
				</tr>
			</table>
			</div>
		<%end if%>
		<table width="100%" class="cell_noborder">
		<tr>
			<td class="common_search_cell_header cell_right" width="<%=xTotalWidth1%>px" style="word-break:break-all;">
				<img src="<%= G_CON_IMG_ICON_CONSTRUCTION %>" class="img_button" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Gokei')" >
				<%If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then%>
					合計
				<%Else%>
					<span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Recipe_Info_Genka_Gokei')" >合計</span>
				<%End If%>
			</td>
			<td class="cell_field_odd cell_right" width="<%=xTotalWidth2%>px" style="word-break:break-all;">
		    	<span id="spanTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalKingaku">&nbsp;</span>
		    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalKingaku" value="0">
			</td>
		    <td class="cell_field_odd cell_right" width="<%=xTotalWidth3%>px">
		    	<span id="spanTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalCalory">&nbsp;</span>
		    	<input type="hidden" id="idTMF310Layer<%=xNewOldDisp%>SecondRecipeTotalCalory" value="0">
			</td>
			<%If apRecipeHtml_IsEditable Then%>
			<td class="common_search_cell_header" width="<%=xTotalWidth4%>px">
		    	&nbsp;
			</td>
			<%end if%>
		</tr>
		</table>
	</div><%'Second終了div%>
	<%end if
	
	'現在の記載されている行数を保持
	
	Dim xFirstAddRow
	Dim xSecondAddRow
	
	if xFirstRecipeCnt = 0 then
		xFirstAddRow = 1
	else
		xFirstAddRow = xFirstRecipeCnt
	end if
	if xSecondRecipeCnt = 0 then
		xSecondAddRow = 1
	else
		xSecondAddRow = xSecondRecipeCnt
	end if
	%>
	<%'現在の記載されている行数を保持%>
	<input type="hidden" id="hidTMF310Layer<%=xNewOldDisp%>FirstRecipeAddKaisu" name="hid<%=xNewOldDisp%>FirstAddKaisu" value="<%=xFirstRecipeCnt%>">	
	<input type="hidden" id="hidTMF310Layer<%=xNewOldDisp%>SecondRecipeAddKaisu" name="hid<%=xNewOldDisp%>SecondAddKaisu" value="<%=xSecondRecipeCnt%>">
	<%
end sub


Sub asTMF310LayerOtherShokuzaiCreateHtml(ByVal vOtherShokuzaiTable, ByVal vNewOldKbn, ByVal vOtherShokuzaiCount)
'************************************************************************
'*  関数名      : Function asTMF310LayerOtherShokuzaiCreateHtml
'*  機能概要    : その他食材html作成
'*  引数        : vNewOldKbn : 新旧区分
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 使用数量＝0の場合空白表示 by 吉村
'************************************************************************
    Dim xIdx
    Dim xIdx2
    Dim xNewOldDisp
    Dim xFirstCount     '第一食材数
    Dim xSecondCount    '第二食材数
    
    Dim xRecipeKubun    'レシピ区分
    Dim xShokuzaiName   '食材名称
    Dim xShokuzaiCount  '使用数量
    Dim xShokuzaiTani   '調理単位
    
    If vNewOldKbn = P_CON_TMF310_LAYER_RECIPE_COMMON Then
        xNewOldDisp = "Common"
    Else
        xNewOldDisp = "New"
    End If
    xFirstCount = 0
    xSecondCount = 0
    
    If apCookProcessTableUseFlg Then
%>
    <tr>
       <td>
            &nbsp;&nbsp;
            <table class="cell_noborder" id="tblTMF310LayerNewReceiptOtherShokuzai" style="width:100%">
            <tr>
                <td colspan="4" class="cell_header_black cell_left">
                    <div style="float:left;margin-top:3px;">その他使用食材　（食材マスタ上に存在しない食材を入力します）</div>
                    <div style="float:left;"><span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF310Layer_Explain_Other_Shokuzai')" >
                            <img src="<%cwStr(G_CON_IMG_BTN_EXPLAIN)%>" class="img_button img_left">
                    </span></div>
                </td>
            </tr>
            <tr>
                <td style="width:40%;" class="search_cell_header_red cell_center">
                    食材名称
                </td>
                <td style="width:10%;" class="search_cell_header_red cell_center">
                    使用数量
                </td>
                <td style="width:10%;" class="search_cell_header_red cell_center">
                    調理単位
                </td>
                <td style="width:40%;" class="search_cell_header_red cell_center">
                    <div class="referenceClass">
                        <img src="<%cwStr(G_CON_IMG_BTN_SUB_ADD_ROW)%>" id="imgTMF310Layer<%cwStr(xNewOldDisp)%>FirstReceiptAddRow" 
                            class="img_button img_right" onclick="asTMF310LayerAddRow('tblTMF310Layer<%cwStr(xNewOldDisp)%>FirstReceiptOtherShokuzai', <%cwStr(vNewOldKbn)%>, 1);">
                        <img src="<%cwStr(G_CON_IMG_BTN_SUB_ADD_ROW)%>" id="imgTMF310Layer<%cwStr(xNewOldDisp)%>SecondReceiptAddRow" style="display:none;"
                            class="img_button img_right" onclick="asTMF310LayerAddRow('tblTMF310Layer<%cwStr(xNewOldDisp)%>SecondReceiptOtherShokuzai', <%cwStr(vNewOldKbn)%>, 2);">
                    </div>
                </td>
            </tr>
            </table>
            <table class="cell_noborder" id="tblTMF310Layer<%cwStr(xNewOldDisp)%>FirstReceiptOtherShokuzai" style="width:100%">
            <%
            If vOtherShokuzaiCount <> 0 Then
                For xIdx = 0 To vOtherShokuzaiCount - 1
                    xRecipeKubun   = CLng(vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_RECIPE_KBN, xIdx))
                    xShokuzaiName  = vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_NAME, xIdx)
                    xShokuzaiCount = vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_COUNT, xIdx)
                    xShokuzaiTani  = CLng(vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_TANI, xIdx))
                    
                    If xRecipeKubun = P_CON_TMF310_LAYER_RECIPEKBN_HANSEIHIN_TENPO Or xRecipeKubun = apintDefaultRecipeSetteiTani Then
            %>
            <tr id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzai_<%cwStr(xFirstCount) %>">
                <td style="width:40%;">
                    <%'食材名称'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiName_<%cwStr(xFirstCount) %>"
                     value="<%cwStr(xShokuzaiName) %>"
                     style="width:300px;" maxlength="50" />
                </td>
                <td style="width:10%;">
                    <%'使用数量'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiUseCount_<%cwStr(xFirstCount) %>"
                     value="<%cwStr(cfIIf(xShokuzaiCount = 0, "", xShokuzaiCount)) %>"
                     class="txtNum10" style="width:70px;" maxlength="10" />
                </td>
                <td style="width:10%;">
                    <%'調理単位'%>
                    <select id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiTani_<%cwStr(xFirstCount) %>">
                    <% For xIdx2 = 0 To UBound(aparrMTaniRecordForSelectBox.RecordTbl, 2) %>
                        <option value="<%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_CODE, xIdx2)) %>" <% cwStr(cfCompareToSelected(xShokuzaiTani, CLng(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_CODE, xIdx2)))) %>><%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_NAME, xIdx2)) %></option>
                    <% Next %>
                    </select>
                </td>
                <td style="width:40%;">
                    <%'削除ボタン'%>
                    <img src="<%cwStr(G_CON_IMG_BTN_SUB_DELETE2)%>" id="imgTMF310Layer<%cwStr(xNewOldDisp)%>FirstReceiptDeleteRow_<%cwStr(xFirstCount) %>"
                     class="img_button img_right referenceClass"
                     onclick="asTMF310LayerdeleteRow(<%cwStr(xFirstCount) %>, <%cwStr(vNewOldKbn)%>, 1);">
                    <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>FirstReceiptDeleteFlg_<%cwStr(xFirstCount) %>" value="0" />
                </td>
            </tr>
            <%
                         xFirstCount = xFirstCount + 1
                    End If
                Next
            End If
            %>
            <tr id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzai_<%cwStr(xFirstCount)%>" class="referenceClass"> 
                <td style="width:40%;">
                    <%'食材名称'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiName_<%cwStr(xFirstCount)%>"
                     style="width:300px;" maxlength="50"/>
                </td>
                <td style="width:10%;">
                    <%'使用数量'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiUseCount_<%cwStr(xFirstCount)%>"
                     class="txtNum10" style="width:70px;" maxlength="10"/>
                </td>
                <td style="width:10%;">
                    <%'調理単位'%>
                    <select id="idTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiTani_<%cwStr(xFirstCount)%>">
                    <% For xIdx2 = 0 To UBound(aparrMTaniRecordForSelectBox.RecordTbl, 2) %>
                        <option value="<%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_CODE, xIdx2)) %>"><%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_NAME, xIdx2)) %></option>
                    <% Next %>
                    </select>
                </td>
                <td style="width:40%;">
                    <%'削除ボタン'%>
                    <img src="<%cwStr(G_CON_IMG_BTN_SUB_DELETE2)%>" id="imgTMF310Layer<%cwStr(xNewOldDisp)%>FirstReceiptDeleteRow_<%cwStr(xFirstCount)%>"
                     class="img_button img_right referenceClass"
                     onclick="asTMF310LayerdeleteRow(<%cwStr(xFirstCount)%>,  <%cwStr(vNewOldKbn)%>, 1);">
                    <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>FirstReceiptDeleteFlg_<%cwStr(xFirstCount)%>" value="0" />
                </td>
            </tr>
            <%
            xFirstCount = xFirstCount + 1
            %>
            </table>
            <table class="cell_noborder" id="tblTMF310Layer<%cwStr(xNewOldDisp)%>SecondReceiptOtherShokuzai" style="display:none;width:100%;">
            <%
            If vOtherShokuzaiCount <> 0 Then
                For xIdx = 0 To vOtherShokuzaiCount - 1
                    xRecipeKubun   = CLng(vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_RECIPE_KBN, xIdx))
                    xShokuzaiName  = vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_NAME, xIdx)
                    xShokuzaiCount = vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_COUNT, xIdx)
                    xShokuzaiTani  = CLng(vOtherShokuzaiTable(P_CON_TMF310_LAYER_COL_OTHER_SHOKUZAI_TANI, xIdx))
                    
                    If xRecipeKubun <> apintDefaultRecipeSetteiTani Then
            %>
            <tr id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzai_<%cwStr(xSecondCount) %>">
                <td style="width:40%;">
                    <%'食材名称'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiName_<%cwStr(xSecondCount) %>"
                     value="<%cwStr(xShokuzaiName) %>"
                     style="width:300px;" maxlength="50" />
                </td>
                <td style="width:10%;">
                    <%'使用数量'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiUseCount_<%cwStr(xSecondCount) %>"
                     value="<%cwStr(cfIIf(xShokuzaiCount = 0, "", xShokuzaiCount)) %>"
                     class="txtNum10" style="width:70px;" maxlength="10" />
                </td>
                <td style="width:10%;">
                    <%'調理単位'%>
                    <select id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiTani_<%cwStr(xSecondCount) %>">
                    <% For xIdx2 = 0 To UBound(aparrMTaniRecordForSelectBox.RecordTbl, 2) %>
                        <option value="<%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_CODE, xIdx2)) %>" <% cwStr(cfCompareToSelected(xShokuzaiTani, CLng(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_CODE, xIdx2)))) %>><%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_NAME, xIdx2)) %></option>
                    <% Next %>
                    </select>
                </td>
                <td style="width:40%;">
                    <%'削除ボタン'%>
                    <img src="<%cwStr(G_CON_IMG_BTN_SUB_DELETE2)%>" id="imgTMF310Layer<%cwStr(xNewOldDisp)%>SecondReceiptDeleteRow_<%cwStr(xSecondCount) %>"
                     class="img_button img_right referenceClass"
                     onclick="asTMF310LayerdeleteRow(<%cwStr(xSecondCount) %>,  <%cwStr(vNewOldKbn)%>, 2);">
                    <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>SecondReceiptDeleteFlg_<%cwStr(xSecondCount) %>" value="0" />
                </td>
            </tr>
            <%
                        xSecondCount = xSecondCount + 1
                    End If
                Next
            End If 
            %>
            <tr id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzai_<%cwStr(xSecondCount)%>" class="referenceClass">
                <td style="width:40%;">
                    <%'食材名称'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiName_<%cwStr(xSecondCount)%>"
                     style="width:300px;" maxlength="50"/>
                </td>
                <td style="width:10%;">
                    <%'使用数量'%>
                    <input type="text" id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiUseCount_<%cwStr(xSecondCount)%>"
                     class="txtNum10" style="width:70px;" maxlength="10"/>
                </td>
                <td style="width:10%;">
                    <%'調理単位'%>
                    <select id="idTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiTani_<%cwStr(xSecondCount)%>">
                    <% For xIdx2 = 0 To UBound(aparrMTaniRecordForSelectBox.RecordTbl, 2) %>
                        <option value="<%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_CODE, xIdx2)) %>"><%cwStr(aparrMTaniRecordForSelectBox.RecordTbl(P_CON_TMF310_LAYER_COL_TANI_NAME, xIdx2)) %></option>
                    <% Next %>
                    </select>
                </td>
                <td style="width:40%;">
                    <%'削除ボタン'%>
                    <img src="<%cwStr(G_CON_IMG_BTN_SUB_DELETE2)%>" id="imgTMF310Layer<%cwStr(xNewOldDisp)%>SecondReceiptDeleteRow_<%cwStr(xSecondCount)%>"
                     class="img_button img_right referenceClass"
                     onclick="asTMF310LayerdeleteRow(<%cwStr(xSecondCount)%>,  <%cwStr(vNewOldKbn)%>, 2);">
                    <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>SecondReceiptDeleteFlg_<%cwStr(xSecondCount)%>" value="0" />
                </td>
            </tr>
            <%
            xSecondCount = xSecondCount + 1
            %>
            </table>
            <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiNumber" value="<%cwStr(xFirstCount) %>" />
            <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiNumber" value="<%cwStr(xSecondCount) %>" />
        </td>
    </tr>
<%
    Else
%>
    <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>FirstOtherShokuzaiNumber" value="0" />
    <input type="hidden" id="hidTMF310Layer<%cwStr(xNewOldDisp)%>SecondOtherShokuzaiNumber" value="0" />
<%
    End If
    
End Sub

Sub asTMF310LayerAddSyokuzaiDetailHtml
'************************************************************************
'*	ファイル名	: Sub asTMF310LayerAddSyokuzaiDetailHtml
'*	版数		: 001
'*	機能概要	: レシピ情報食材追加
'*	備考		:
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************

%>

<table width="100%" align="center" class="cell_noborder">
	<tr>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODCD)%>" class="cell_field_odd" style="word-break:break-all;">
	    	<%=apStrSyokuzaiCd%>
		</td>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_FOODNM)%>" class="cell_field_odd" style="word-break:break-all;">
	    	<%=apStrSyokuzaiNm%>
		</td>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_AMOUNT)%>" class="cell_field_odd">
	    	<input type="text" value="" style="width:100%;text-align:right;">
		</td>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_COOK_TANNI)%>" class="cell_field_odd cell_center">
	    	<%=apStrTyoritani%>
		</td>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_TANKA)%>" class="cell_field_odd cell_right">
	    	<%=apStrTanka%>
		</td>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_MONEY)%>" class="cell_field_odd cell_right">
	    	&nbsp;
		</td>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_CALORIE)%>" class="cell_field_odd cell_right">
	    	<%=apStrCalory%>
		</td>
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_HACCHU)%>" class="cell_field_odd cell_center">
	    	<input type="checkbox">
		</td>							
		<td style="width:<%cwStr(P_CON_TMF310_LAYER_RECIPE_INFO_WIDTH_DELETE)%>" class="cell_field_odd cell_center">				    	
			<img src="<% = G_CON_IMG_BTN_SUB_DELETE2 %>" id="imgTMF310LayerSubSearch" alt="削除" class="img_center img_button"
			 onclick="asTMF310LayerDelCommonSyokuzai(<%=CLng(apIntAddKaisu)%>);" />	
		</td>
	</tr>
</table>
<div id="divTMF310LayerCommonRecipeData<%=CLng(apIntAddKaisu) +1%>"></div>
<%
End Sub
%>

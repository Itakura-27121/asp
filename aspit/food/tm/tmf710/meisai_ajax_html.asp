<!-- meisai_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai_HachuRoute()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_HachuRoute()
'*  機能概要    : 明細検索結果画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'*              : Rev 14.6.2  レイアウト調整 by tamura
'*              : Rev 14.6.24 選択営業所解除かつ未締データ存在時、メッセージ表示対応 by tamura
'************************************************************************

	Dim xIdx
	Dim xMeisaiIdx
	Dim xHachumotoWidth
	
	if apintRdoHachuMotoKbn = 1 then
		xHachumotoWidth = "510px"
	else
		xHachumotoWidth = "510px"
	end if
%>
<%
'--------------------------------------------------
' 明細結果表示部 ヘッダー部(基本設定など)
'--------------------------------------------------
%>
<div id="divHachuRouteArea">
<br>
<%if apExistsNakaChoaiFlag = 1 then%>
<table style="width:860px;">
	<tr>
		<td>
<div>
	<table style="width:860px;">
<%else%>
<table style="width:829px;">
	<tr>
		<td>
<div>
	<table style="width:829px;">
<%end if%>
		<tr>
			<td class="cell_left">
				■発注ルート&nbsp;&nbsp;&nbsp;&nbsp;<span class="spanLink" id="spanHachuRouteDispChange" onclick="asHachuRouteDispChange()">非表示にする</span>
			</td>
		</tr>
	</table>
<div id="divHachuRoute" class="divKensakuFrame">
	<table cellspacing="3">
		<tr>
			<td class="cell_left">
				納品先企業&nbsp;：&nbsp;<%=apstrSelKigyoMei%>
			</td>
		</tr>
		<tr>
			<td class="cell_left">
				納品先店舗&nbsp;：&nbsp;<%=apstrSelTenpoMei%>
			</td>
		</tr>
	</table>
<%if apExistsNakaChoaiFlag = 1 then%>
	<table style="width:600px;">
<%else%>
	<table style="width:600px;">
<%end if%>
		<tr>
			<td style="width:<%=xHachumotoWidth%>;" nowrap>
				<table class="tbl_radius tbl_shadow" style="width:600px;">
					<colgroup>
						<col width="114px">
					<%if apExistsNakaChoaiFlag = 1 then%>
						<col width="384px">
					<%else%>
						<col width="330px">
					<%end if%>
					</colgroup>
					<tr>
						<td class="cell_header cell_center" colspan="2" nowrap>
							<%if apintRdoHachuMotoKbn = 1 then%>
								&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
							<%end if%>
							<span style="display:inline-block;vertical-align:middle;">発注元
							</span>
							<%if apintRdoHachuMotoKbn = 1 then%>
								&nbsp;<span style="display:inline-block;vertical-align:middle;"><img src="<% = G_CON_IMG_ICON_REQUIRED %>"/></span>
							<%end if%>
						</td>
					</tr>
					<tr>
				        <td class="cell_header" nowrap>
				            発注元区分
				        </td>
				        <td class="cell_field" nowrap>
				        	<%if apExistsNakaChoaiFlag = 1 then%>
					            <span style="vertical-align: top;">
					            <input type="radio" value="0" name="rdoHachuMotoKbn" id="rdoHachuMotoKbn_0" onclick="asChangeHachuMotoKbnMethod();$('#hidMeisaiChangeFlag').val(1);" >
					            <label for="rdoHachuMotoKbn_0">納品先と同じ</label>
					            <input type="radio" value="1" name="rdoHachuMotoKbn" id="rdoHachuMotoKbn_1" onclick="asChangeHachuMotoKbnMethod();$('#hidMeisaiChangeFlag').val(1);" >
					            <label for="rdoHachuMotoKbn_1">納品先と異なる</label>
					            </span>
					        <%else%>
					        	納品先と同じ
					        	<input type="radio" value="0" name="rdoHachuMotoKbn" id="rdoHachuMotoKbn_0" style="display:none;" >
					        <%end if%>
				        </td>
					</tr>
				 <%if apExistsNakaChoaiFlag = 1 then%>
					<tr class="clsTrNakaChyoai" style="display:none;">
						<td class="cell_header_search HacchuMotoShiiresakiSearchAreaOpener_TN" id="tdHacchuMotoShiiresakiSearchArea" onclick="$('#hidMeisaiChangeFlag').val(1);">
							<span class="LayerTitle">中帳合</span>
							<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;" onclick="$('#hidMeisaiChangeFlag').val(1);">
							<input type="hidden" class="Id_SelectBox" value="idHacchuMotoShiiresakiSelector" />
							<input type="hidden" class="LayerTop" value="" />
							<input type="hidden" class="LayerLeft" value="" />
							&nbsp;<span style="display:inline-block;vertical-align:middle;"><img src="<% = G_CON_IMG_ICON_REQUIRED %>"/></span>
						</td>
						<td class="cell_field" style="padding: 3px;">
							<table width="99%">
							<tr>
								<td width="160px">
									<input type="text" id="idHacchuMotoShiiresakiSelector_Text" maxlength="20" class="txtAlphabet" style="width:158px"/>
								</td>
								<td>
									<select id="idHacchuMotoShiiresakiSelector" name="selHacchuMotoShiiresaki" style="display:inline;width:99%" onclick="$('#hidMeisaiChangeFlag').val(1);">
									</select>
									<input type="hidden" id="idHacchuMotoShiiresakiSelector_InitValue"    value="<% = clng(aplngNakaChoaiSettei) %>">
									<input type="hidden" id="idHacchuMotoShiiresakiSelector_FlagNoMiddle" value="<% = 0 %>">
								</td>
							</tr>
							</table>
						</td>
					</tr>
					<tr class="clsTrNakaChyoai" style="display:none;">
						<td class="cell_header" nowrap>
							中帳合営業所&nbsp;<span style="display:inline-block;vertical-align:middle;"><img src="<% = G_CON_IMG_ICON_REQUIRED %>"/></span>
						</td>
						<td class="cell_field" style="padding: 3px;">
							<select id="idHacchuMotoShiiresakiEigyoshoSelector" name="selHacchuMotoShiiresakiEigyosho" style="display:inline;width:98%" onclick="$('#hidMeisaiChangeFlag').val(1);">
							</select>
							<input type="hidden" id="idHacchuMotoShiiresakiEigyoshoSelector_InitValue"    value="<% = clng(apintNakaCyoaiEigyosyoCode) %>">
							<input type="hidden" id="idHacchuMotoShiiresakiEigyoshoSelector_IdShiiresaki" value="idHacchuMotoShiiresakiSelector">
						</td>
					</tr>
				<%end if%>
				</table>
			</td>
			<td style="width:40px;">
				<img src="<% = P_CON_IMG_YAJIRUSHI %>" />
			</td>
			<td style="width:150px;" nowrap>
				<table style="width:150px;">
					<tr>
						<td class="cell_NakaCyoaiheader cell_center">
							自社
						</td>
					</tr>
					<tr>
						<td class="TdMeisai cell_center" nowrap>
							&nbsp;<%=apstrLogonEigyosyoMei%>&nbsp;
						</td>
					</tr>
				</table>
			</td>
			<td style="width:40px;">
				<img src="<% = P_CON_IMG_YAJIRUSHI %>" />
			</td>
			<td style="width:150px;" nowrap>
				<table style="width:150px;">
					<tr>
						<td class="cell_header cell_center">
							発注先
						</td>
					</tr>
					<tr>
						<td class="TdSentakuHachuSaki cell_center">
							&nbsp;選択営業所&nbsp;
						</td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</div>
</div>
</td>
</tr>
</table>
</div>
<input type="hidden" id="selKigyoCode"             value="<% = aplngSelKigyoCode %>" />
<input type="hidden" id="selTenpoCode"             value="<% = aplngSelTenpoCode %>" />
<input type="hidden" id="hidHachuMotoEigyosyoCode" value="<% = apintNakaCyoaiEigyosyoCode%>" />

<div id="divMeisaiUpdate" style="display:none;"></div>
<%
	'JavaScript呼び出し処理
	call asCreateJavascriptHtml_MeisaiAjax
	
end sub
%>
<%
Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 明細検索結果画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
	'■ワーク取得データ
	Const CON_HACHUSAKISHIIRECD     = 0
	Const CON_HACHUSAKIEIGYOSYOCD   = 1
	Const CON_HYOJISHIIRESAKICD     = 2
	Const CON_SHIIRESAKIMEI         = 3
	Const CON_EIGYOSYOMEI          	= 4
	Const CON_KIHONHACHUSAKIFLAG    = 5
	Const CON_SENTAKUFLAG      		= 6
	Const CON_HENKOFLAG     		= 7
	Const CON_HYOJIJUN          	= 8
	Const CON_SHIIRESAKISENTAKUFLAG	= 9
	
%>
<div id="divMeisaiResult">
<br>
<%
'--------------------------------------------------
' 明細結果表示部 ページ部
'--------------------------------------------------
	call asCreateHtml_Meisai_Search_PageHeader

'--------------------------------------------------
' 明細結果表示部 明細部
'--------------------------------------------------
	Dim xIdx
	Dim xHourIdx
	Dim xHour
	Dim xMinuteIdx
	Dim xMinute
	

	Dim xShiiresakiKihonSettei
	Dim xMeisaiIndex
	Dim xBackShiiresaki
	Dim xClassField
	Dim xKihonHachusakiDisp
	Dim xImgSrc
	
%>
<table class="tbl_radius tbl_shadow" cellpadding="0" cellspacing="0" style="width:611px">
	<tr>
		<td>
		<div>
			<table class="tbl_radius tbl_shadow">
				<tr>
					<td class="cell_header cell_center" style="width:400px;" nowrap>
						営業所名
					</td>
					<td class="cell_header cell_center" style="width:80px;" nowrap>
						基本発注先
					</td>
					<td class="cell_header cell_center" style="width:80px;" nowrap>
						発注先選択
					</td>
				</tr>
			</table>	
		</div>
		</td>
	</tr>
	<tr>
		<td valign="top">
		<div id="divMeisaiScroll" style="overflow:auto;width:611px">
			<table class="tbl_radius tbl_shadow" width="594px">
<%
	'初期化
	xBackShiiresaki = ""
	
for xMeisaiIndex = 0 to ubound(aparrMeisaiData,2)
	xClassField = ""
	'基本発注先の設定判断
	if cint(aparrMeisaiData(CON_KIHONHACHUSAKIFLAG,xMeisaiIndex)) = 1 then
		xKihonHachusakiDisp = "基本"
	else
		xKihonHachusakiDisp = " "
	end if

	if cint(aparrMeisaiData(CON_SENTAKUFLAG,xMeisaiIndex)) = 1 then
		xClassField = "TdSentakuHachuSaki"
		xImgSrc     = P_CON_IMG_BTN_KAIJO
	else
		xClassField = "TdMeisai"
		xImgSrc     = P_CON_IMG_BTN_SENTAKU
	end if
	%>
	
	<%if cstr(xBackShiiresaki) <> cstr(aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)) then%>
	<%'仕入先ヘッダー%>
				<tr>
					<td class="cell_break_level1" colspan="3">
						<span>
						<%=aparrMeisaiData(CON_HYOJISHIIRESAKICD,xMeisaiIndex)%>：<%=aparrMeisaiData(CON_SHIIRESAKIMEI,xMeisaiIndex)%>&nbsp;&nbsp;
						</span>
					</td>
				</tr>
	<%end if%>
	<%'営業所部%>
				<tr>
					<%'営業所名%>
					<td id="tdEigyosyoMei_<%=xMeisaiIndex%>" class="<%=xClassField%> cell_left tdName_<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>" style="width:410px;">
						&nbsp;<%=aparrMeisaiData(CON_EIGYOSYOMEI,xMeisaiIndex)%>
					</td>
					<%'基本発注先%>
					<td id="tdKihonHachuSaki_<%=xMeisaiIndex%>" class="<%=xClassField%> cell_center tdName_<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>" style="width:90px">
						<%=xKihonHachusakiDisp%>
					</td>
					<%'発注先選択%>
					<td id="tdHachuSakiSentaku_<%=xMeisaiIndex%>" class="<%=xClassField%> cell_center  tdName_<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>" style="width:90px">
						<img src="<% = xImgSrc %>" id="idImgHachuSakiSentaku_<%=xMeisaiIndex%>" class="img_button imgName_<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>"  onMouseOver="imgHachuSakiSentakuGazoOver(<%=xMeisaiIndex%>,<%=aparrMeisaiData(CON_SENTAKUFLAG,xMeisaiIndex)%>)" onMouseOut="imgHachuSakiSentakuGazoOut(<%=xMeisaiIndex%>,<%=aparrMeisaiData(CON_SENTAKUFLAG,xMeisaiIndex)%>)" onclick="asClickHachusakiSentaku(<%=xMeisaiIndex%>,<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>)" />
					</td>
				</tr>
	<%xBackShiiresaki = aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>
	<input type="hidden" id="idhidShiiresakiCD_<%=xMeisaiIndex%>"       value="<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>">
	<input type="hidden" id="idhidEigyosyoCD_<%=xMeisaiIndex%>"         value="<%=aparrMeisaiData(CON_HACHUSAKIEIGYOSYOCD,xMeisaiIndex)%>">
	<input type="hidden" id="idhidMeisaiGyoNo_<%=xMeisaiIndex%>"        value="<%=aparrMeisaiData(CON_HYOJIJUN,xMeisaiIndex)%>">
	<input type="hidden" id="idhidHachusakiSentaku_<%=xMeisaiIndex%>"   value="<%=aparrMeisaiData(CON_SENTAKUFLAG,xMeisaiIndex)%>" name="nHachusakiSentaku_<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>">
	<input type="hidden" id="idShiiresakiKaijo_<%=xMeisaiIndex%>"       value="0" name="nShiiresakiKaijo_<%=aparrMeisaiData(CON_HACHUSAKISHIIRECD,xMeisaiIndex)%>">
	<input type="hidden" id="idhidMeisaiChangeFlag_<%=xMeisaiIndex%>"   value="0" class="clsMeisaiChangeFlag_<%=aparrMeisaiData(CON_HENKOFLAG,xMeisaiIndex)%>">
<%next%>
	<input type="hidden" id="hidMeisaiDataCount"         value="<%=ubound(aparrMeisaiData,2) + 1%>">
			</table>
		</div>
		</td>
	</tr>
</table>
</div>

<script type="text/javascript">
<!--
	<%'スクロール調整%>	
	asScrollHeightControl();
	$("#imgUpdate").show();
// -->
</script>
<%
End Sub
%>
<%
Sub asCreateHtml_Meisai_Search_PageHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_PageHeader()
'*  機能概要    : 明細検索結果画面ページヘッダーのHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
	Dim xIdx
	Dim xPage
	Dim xPageMax
	Dim xVisibleBtnPrev
	Dim xVisibleBtnNext
	
	' 現在ページ
	xPage = apintSelPage
	' 総ページ数
	xPageMax = (apintRcdCount + apintMeisai_MaxCount_Meisai -1) \ apintMeisai_MaxCount_Meisai
	' ボタン表示制御
	If xPage = 1 Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If xPage = xPageMax Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
	
%>
<div id="divMeisaiResultPage">
    <table class="tbl_radius tbl_shadow" style="width:906px;">
        <tr>
			<td width="150px" nowrap>
				<table>
					<tr>
						<td width="45px">
							<div class="TdSentakuHachuSaki" style="height:26px">&nbsp;</div>
						</td>
						<td>
							・・・選択発注先
						</td>
					</tr>
				</table>
			</div>
			</td>
			<td width="50px">
				&nbsp;
			</td>
			<td width="10px">
				&nbsp;
			</td>
	        <td width="45px">
		        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
		         onclick="asPageMove_Meisai(this);" />
	        </td>
	        <td width="45px">
		        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
		         onclick="asPageMove_Meisai(this);" />
	        </td>
	        <td width="200px" class="cell_center" nowrap>
	        	<table>
	        		<tr>
	        			<td>
			                <select id="selMeisai_Page" class="selNum4" style="vertical-align:middle;" onchange="asPageMove_Meisai(this)">
					        <%	For xIdx = 1 To xPageMax %>
						        <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
					        <%	Next %>
					        </select>
					    </td>
					    <td>
		        			/<% = xPageMax %>ページ
					    </td>
				        <td width="60px" class="cell_left" nowrap>
					        （<%=apintRcdCount%>件）
				        </td>
					</tr>
				</table>
	        </td>
	        <td width="45px">
		        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
		         onclick="asPageMove_Meisai(this);" />
	        </td>
	        <td width="45px">
		        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
		         onclick="asPageMove_Meisai(this);" />
	        </td>
	        <td width="20px">
		        &nbsp;
	        </td>
	        <td width="200px" class="cell_left">
				<table>
					<tr>
						<td>
							表示件数
						</td>
						<td>
					        <select id="selMeisai_MaxCount_Meisai" class="selNum3" onchange="asChangeHyojiKensu(this.value)">
					        <% For xIdx = 0 To UBound(aparrMaxCount) %>
						        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintMeisai_MaxCount_Meisai, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
					        <% Next %>
					        </select>
						</td>
						<td>
							件
						</td>
					</tr>
				</table>
	        </td>
            <td></td>
            <td class="cell_right">
                &nbsp;
            </td>
        </tr>
    </table>
<!--明細の総数-->
<input type="hidden" id="intMeisai_RcdCount"      value="<%=apintRcdCount%>">
<input type="hidden" id="hidMeisai_RcdNumber"     value="<% = aplngRcdNumber %>" />
<input type="hidden" id="hidMeisai_PageMax"       value="<% = xPageMax %>" />

<input type="hidden" id="hidstrWkCreateDateTime"  value="<% = apstrWkCreateDateTime %>" />
</div>
<%
End Sub
%>

<%
Sub asCreateHtml_Error(vMsgFlag)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Error()
'*  機能概要    : エラー画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
Dim xMsg
	
	select case cint(vMsgFlag)
		case P_CON_TENPO_EIGYOSYO_RELATION_DATA_NONE
			xMsg = "選択した納品先との間に取引設定が存在しません"
		case P_CON_EIGYOSYO_EIGYOSYO_RELATION_DATA_NONE
			xMsg = "選択した中帳合との間に営業所間取引設定が存在しません"
		case else
			xMsg = Response.Write(MSG_ERR001)
	end select

%>
<table height="200px" width="95%">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%=xMsg%>
		<br><br><br></strong></font>
	</td>
</tr>
</table>
<%
end sub
%>
<%
Sub asCreateHtml_UpdateResult()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UpdateResult()
'*  機能概要    : 更新結果画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.6.24 新規作成 by tamura
'************************************************************************
Dim xIdx
%>

<br>
<div id="idResultMessageBlock" style="display:block;margin-top:20px; margin-bottom:20px;">
	<table style="width:900px; height:300px;">
		<tr>
			<td class="forMessage divMessage cell_center" style="vertical-align:middle;"><%= MSG_INF003%></td>
		</tr>
		<%if apintMishimeShiiresakiDataCount > 0 then%>
			<tr>
				<td class="forMessage divMessage cell_center" style="vertical-align:middle;">
					以下の仕入先は未確定の発注データが存在した状態で発注先設定が解除されました。
					<br>対象仕入先の発注データは確定されませんので注意して下さい。
					<br>
					<%for xIdx = 0 to apintMishimeShiiresakiDataCount -1%>
						<br>
						<%=aparrMishimeShiiresakiData(1,xIdx)%>
					<%next%>
				</td>
			</tr>
		<%end if%>
	</table>
</div>
<%
end sub
%>
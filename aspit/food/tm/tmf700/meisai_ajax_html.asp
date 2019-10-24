<!-- meisai_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_Meisai_SearchKihonSettei()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_SearchKihonSettei()
'*  機能概要    : 明細検索結果画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
'■基本設定初期選択値
Const CON_KIHONNOHINREADTIME         	= 0
Const CON_KIHONHACHUSHIMEJIKAN         	= 7
Const CON_KIHONSYUKUJITUJUTYUHAISOFLAG  = 14


	Dim xIdx
	Dim xMeisaiIdx
	Dim xHourIdx
	Dim xHour
	Dim xMinuteIdx
	Dim xMinute
	Dim xRdoKihonSyukujituSetteiOK
	Dim xRdoKihonSyukujituSetteiNG
	
	'基本設定祝日発注納品
'	if cint(aparrKihonSetteiData(CON_KIHONSYUKUJITUJUTYUHAISOFLAG, 0)) = 1 then
'		xRdoKihonSyukujituSetteiOK = "checked"
'		xRdoKihonSyukujituSetteiNG = ""
'	else
'		xRdoKihonSyukujituSetteiOK = ""
'		xRdoKihonSyukujituSetteiNG = "checked"
'	end if
	
%>
<%
'--------------------------------------------------
' 明細結果表示部 ヘッダー部(基本設定など)
'--------------------------------------------------
%>
<br>
<div class="" style="width:100%;">
<div id="divMeisaiResultHeader">
	<table style="width:1106px;">
			<tr>
				<td style="width:<%=xWidthHeaderKotei%>px;" nowrap>
					<div class="setteiTaisho" style="width:<%=xWidthHeaderKotei%>px;">
						<div style="vertical-align: middle;height:28px;display:table-cell;">
							&nbsp;&nbsp;設定対象：
							<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
								<%=apstrSetteiTaisyoMongonHachu%>
							<%else%>
								<%=apstrSetteiTaisyoMongonShiire%>
							<%end if%>
						</div>
					</div>
				</td>
				<td class="cell_right">
					<div id="divReflectShimePatternList"></div>
				</td>
			</tr>
	</table>
</div>
</div>
<div id="divMeisaiUpdate" class="" style="display:none;"></div>
<%
	'JavaScript呼び出し処理
	call asCreateJavascriptHtml_MeisaiAjax
%>
<%
end sub
%>
<%
Sub asCreateHtml_Meisai_Search_Hachu()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Hachu()
'*  機能概要    : 明細検索結果画面(自社⇒発注先仕入先)のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	'■ワーク取得データ
	Const CON_GYOBANGO          			= 0
	Const CON_TORIHIKISHIIRESAKICD         	= 1
	Const CON_TORIHIKIEIGYOSYOCD          	= 2
	Const CON_HYOJITORIHIKISHIIRESAKICD     = 3
	Const CON_TORIHIKISHIIRESAKIMEI         = 4
	Const CON_TORIHIKIEIGYOSYOMEI          	= 5
	Const CON_KIHONHACHUSAKIEIGYOSYOCD      = 6
	Const CON_KIHONHACHUSAKIEIGYOSYOMEI     = 7
	Const CON_TORIHIKISETTEIFLAG          	= 8
	Const CON_SOSHINHOHOKUBUN          		= 9
	Const CON_NOHINREADTIME          		= 10
	Const CON_HACHUSHIMEJIKAN          		= 17
	Const CON_SYUKUJITUJUTYUHAISOFLAG       = 24
	Const CON_KIHONHAISOSAKIHENKOFLAG       = 25
	Const CON_TORIHIKISETTEIHENKOFLAG       = 26
	
%>
<div id="divMeisaiResult" style="width:1106px;">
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
	

	Dim xShiiresakiHeaderKihonSetteiDisp
	Dim xShiiresakiKihonSettei
	Dim xMeisaiIndex
	Dim xBackShiiresaki
	Dim xClassField
	Dim xKihonHachusakiDisp
	Dim xKihonSentakuGazoPath
	Dim xKihonSettei
	Dim xTorihikiSetteiCheck
	Dim xTorihikiSetteiDisabled
	Dim xRdoSyukujituSetteiDisp
	Dim xHachujikan
	Dim xStyleField					'画像/リスト表示・非表示
	
	Dim xHyojiGyosu
	Dim xMeisaiHyojiGyosu
	Dim xShiiresakiHeaderHyojiGyosu

%>
<table class="tbl_radius tbl_shadow" cellpadding="0px" cellspacing="0px">
	<tr>
		<td>
		<div>
			<table>
				<tr>
					<td class="search_cell_header2 cell_center" style="width:<%=xWidthTorihikiSettei%>px;height:56px;" nowrap>
						取引<br>設定
					</td>
					<td class="search_cell_header2 cell_center" style="width:<%=xWidthEigyousyoNm%>px;height:56px;" nowrap>
						営業所名
					</td>
					<td class="search_cell_header2 cell_center" style="width:<%=xWidthKihonHachuSaki%>px;height:56px;" nowrap>
						基本<br>発注先
					</td>
					<td class="search_cell_header2 cell_center" style="width:<%=xWidthHachusyoSoshinhoho%>px;height:56px;" nowrap>
						発注書<br>送信方法
					</td>
					<td class="search_cell_header2 cell_center" style="width:<%=xWidthKihonSetteiHanei%>px;height:56px;" nowrap>
						締設定<br>修正
					</td>
				</tr>
			</table>	
		</div>
		</td>
		<td>
	    <div id="divMeisaiHeader" style="overflow:hidden;" class="">
			<table class="tbl_radius tbl_shadow" style="width:<%=xWidthHeaderScroll%>px;">
				<%for xIdx = 0 to 6%>
					<colgroup width="<%=xWidthHachubi%>"px></colgroup>
				<%next%>
				<%for xIdx = 0 to 6%>
					<colgroup width="<%=xWidthHachujikan%>"px></colgroup>
				<%next%>
				<colgroup width="<%=xWidthSyukujitusettei%>"px></colgroup>
				<tr>
					<td class="search_cell_header cell_center divMeisaiHeader" colspan="7">
						発注締日
					</td>
					<td class="search_cell_header cell_center divMeisaiHeader" colspan="7">
						発注締時間
					</td>
					<td class="search_cell_header cell_center divMeisaiHeader" rowspan="2">
						祝日発注<br>祝日納品
					</td>
				</tr>
				<tr>
					<%for xIdx = 0 to 6%>
						<td class="search_cell_header cell_center divMeisaiHeader">
							<%=asGetWeekDay(xIdx)%>曜納品
						</td>
					<%next%>
					<%for xIdx = 0 to 6%>
						<td class="search_cell_header cell_center divMeisaiHeader">
							<%=asGetWeekDay(xIdx)%>曜発注
						</td>
					<%next%>
				</tr>
			</table>
		</div>
		</td>
	</tr>
	<tr>
		<td valign="top">
		<div id="divLeftColumn" style="overflow:hidden;">
			<table class="tbl_radius tbl_shadow">
<%
	'初期化
	xBackShiiresaki = ""
	xTorihikiSetteiDisabled = ""
	xTorihikiSetteiCheck    = ""
	
	'表示行数（スクロール高さ調節）
	xHyojiGyosu = 0
	xMeisaiHyojiGyosu = 0
	xShiiresakiHeaderHyojiGyosu = 0
	
for xMeisaiIndex = 0 to ubound(aparrMeisaiData,2)
	'基本発注先仕入先判断
	if aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOCD,xMeisaiIndex) <> "" then
		if aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOMEI,xMeisaiIndex) <> "" then
			xShiiresakiHeaderKihonSetteiDisp = aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOMEI,xMeisaiIndex)
		else
			xShiiresakiHeaderKihonSetteiDisp = "営業所無し"
		end if
		xShiiresakiKihonSettei = 1
	else
		xShiiresakiHeaderKihonSetteiDisp = "設定無し"
		xShiiresakiKihonSettei = 0
	end if

	'取引設定判断
	if cint(aparrMeisaiData(CON_TORIHIKISETTEIFLAG,xMeisaiIndex)) = 1 then
		xTorihikiSetteiCheck = "checked"
		xClassField = "TdMeisai"
		xStyleField = "style='display:block;'"
		xTorihikiSetteiDisabled = ""
	else
		xTorihikiSetteiCheck = ""
		xClassField = "cell_field_Torihikinasi"
		xStyleField = "style='display:none;'"
		xTorihikiSetteiDisabled = ""
	end if
	
	'基本発注先の設定判断
	if isnull(aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOCD,xMeisaiIndex)) then
		xKihonSentakuGazoPath = P_CON_IMG_BTN_SENTAKU
		xKihonSettei = 0
	elseif cstr(aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOCD,xMeisaiIndex)) = cstr(aparrMeisaiData(CON_TORIHIKIEIGYOSYOCD,xMeisaiIndex)) then
		xClassField = "TdKihonSettei"
		xKihonSentakuGazoPath = P_CON_IMG_BTN_KAIJO
		xKihonSettei = 1
		xTorihikiSetteiCheck    = "checked"		'基本設定の場合は、取引設定チェックボックスチェックかつ制御不可
		xTorihikiSetteiDisabled = " disabled"	'基本設定の場合は、取引設定チェックボックスチェックかつ制御不可
		xStyleField = "style='display:block;'"
	else
		xKihonSentakuGazoPath = P_CON_IMG_BTN_SENTAKU
		xKihonSettei = 0
	end if
	
	'祝日発注納品
	if cint(aparrMeisaiData(CON_SYUKUJITUJUTYUHAISOFLAG,xMeisaiIndex)) = 1 then
		xRdoSyukujituSetteiDisp = "可"
	else
		xRdoSyukujituSetteiDisp = "不可"
	end if
	
	%>
	
	<%if cstr(xBackShiiresaki) <> cstr(aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)) then%>
	<%'仕入先ヘッダー%>
				<tr>
					<td class="cell_break_level1" colspan="5">
						<p class="text_ellipsis"  style="height:20px;width:<%=xWidthHeaderKotei%>px">
						<%=aparrMeisaiData(CON_HYOJITORIHIKISHIIRESAKICD,xMeisaiIndex)%>：<%=aparrMeisaiData(CON_TORIHIKISHIIRESAKIMEI,xMeisaiIndex)%>&nbsp;&nbsp;
						基本発注先：<%=xShiiresakiHeaderKihonSetteiDisp%>
						</p>
					</td>
				</tr>
				<%xHyojiGyosu = xHyojiGyosu + 1
				  xShiiresakiHeaderHyojiGyosu = xShiiresakiHeaderHyojiGyosu + 1%>
	<%end if%>
	<%'営業所部%>
				<tr>
					<%'取引設定%>
					<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>" style="width:<%=xWidthTorihikiSettei + 10%>px">
						<input type="checkbox" id="chkTorihikiSettei_<%=xMeisaiIndex%>" class="clsChkTorihikiSettei" <%=xTorihikiSetteiCheck%> <%=xTorihikiSetteiDisabled%>  onclick="asChangeMeisai(<%=xMeisaiIndex%>);asChangeTorihikiSettei(<%=xMeisaiIndex%>)"/>
					</td>
					<%'営業所名%>
					<td class="<%=xClassField%> clsTdGyo<%=xMeisaiIndex%>" style="width:<%=xWidthEigyousyoNm + 10%>px;">
						&nbsp;<%=aparrMeisaiData(CON_TORIHIKIEIGYOSYOMEI,xMeisaiIndex)%>
					</td>
					<%'基本発注先%>
					<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>" style="width:<%=xWidthKihonHachuSaki  + 10%>px">
						<img src="<% = xKihonSentakuGazoPath %>" id="imgKihonSentakuGazoId<%=xMeisaiIndex%>" class="img_button" <%=xStyleField%>  onMouseOver="imgKihonGazoOver(<%=xMeisaiIndex%>,<%=xKihonSettei%>)" onMouseOut="imgKihonGazoOut(<%=xMeisaiIndex%>,<%=xKihonSettei%>)" onclick="asClickKihonHachusaki(<%=xMeisaiIndex%>,<%=xShiiresakiKihonSettei%>,<%=xKihonSettei%>,'<%=aparrMeisaiData(CON_TORIHIKIEIGYOSYOMEI,xMeisaiIndex)%>')" />
					</td>
					<%'発注送信方法%>
					<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>" style="width:<%=xWidthHachusyoSoshinhoho + 10%>px">
						<%if isnull(aparrMeisaiData(CON_SOSHINHOHOKUBUN,xMeisaiIndex)) then%>
							<select id="idSelHachuSoshinhoho_<%=xMeisaiIndex%>" name="nameSelHachuSoshinhoho_<%=xMeisaiIndex%>" class="sel_100per clsSelSoshinhoho" onchange="asChangeMeisai(<%=xMeisaiIndex%>)" <%=xStyleField%>>
				 				<% For xIdx = 0 To UBound(aparrConstSoshinhohoHachu) %>
									<option value="<% = aparrConstSoshinhohoHachu(xIdx) %>"><% = aparrConstSoshinhohoHachuDisp(xIdx) %></option>
						        <% Next %>
							</select>
						<%else%>
							<select id="idSelHachuSoshinhoho_<%=xMeisaiIndex%>" class="sel_100per clsSelSoshinhoho" onchange="asChangeMeisai(<%=xMeisaiIndex%>)" <%=xStyleField%>>
						        <% For xIdx = 0 To UBound(aparrConstSoshinhohoHachu) %>
									<option value="<% = aparrConstSoshinhohoHachu(xIdx) %>" <% = cfCompareToSelected(cint(aparrMeisaiData(CON_SOSHINHOHOKUBUN,xMeisaiIndex)), aparrConstSoshinhohoHachu(xIdx)) %>><% = aparrConstSoshinhohoHachuDisp(xIdx) %></option>
						        <% Next %>
							</select>
						<%end if%>
					</td>
					<%'締設定修正%>
					<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>" style="width:<%=xWidthKihonSetteiHanei + 10%>px">
						<img src="<% = P_CON_IMG_BTN_SYUSEI %>" id="idShimeSyusei_<%=xMeisaiIndex%>" class="img_button" <%=xStyleField%>  onMouseOver="imgShimeSyuseiOver(<%=xMeisaiIndex%>)" onMouseOut="imgShimeSyuseiOut(<%=xMeisaiIndex%>)" onclick="afOpenShimeSetteiHojoPatternModifyLayer(<%=xMeisaiIndex%>)" />
					</td>
				</tr>
				<%xHyojiGyosu = xHyojiGyosu + 1
				  xMeisaiHyojiGyosu = xMeisaiHyojiGyosu + 1%>
	<%xBackShiiresaki = aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)%>
<%next%>
			</table>
		</div>
		</td>
		<td valign="top">
			<div id="divMeisaiScroll" style="overflow:auto;width:600px;" onscroll="$('#divMeisaiHeader').scrollLeft(this.scrollLeft);$('#divLeftColumn').scrollTop(this.scrollTop);">
			<table class="tbl_radius tbl_shadow" style="width:<%=xWidthHeaderScroll %>px;">
<%
	'初期化
	xBackShiiresaki = ""
	xTorihikiSetteiDisabled = ""
	xTorihikiSetteiCheck    = ""

for xMeisaiIndex = 0 to ubound(aparrMeisaiData,2)
	'基本発注先仕入先判断
	if aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOCD,xMeisaiIndex) <> "" then
		xShiiresakiHeaderKihonSetteiDisp = aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOCD,xMeisaiIndex)
		xShiiresakiKihonSettei = 1
	else
		xShiiresakiHeaderKihonSetteiDisp = "設定無し"
		xShiiresakiKihonSettei = 0
	end if

	'祝日発注納品
	if cint(aparrMeisaiData(CON_SYUKUJITUJUTYUHAISOFLAG,xMeisaiIndex)) = 1 then
		xRdoSyukujituSetteiDisp = "可"
	else
		xRdoSyukujituSetteiDisp = "不可"
	end if
	
	'取引設定判断
	if cint(aparrMeisaiData(CON_TORIHIKISETTEIFLAG,xMeisaiIndex)) = 1 then
		xTorihikiSetteiCheck = "checked"
		xClassField = "TdMeisai"
		xStyleField = "style='display:block;'"
	else
		xClassField = "cell_field_Torihikinasi"
		xStyleField = "style='display:none;'"
		xRdoSyukujituSetteiDisp = ""
	end if
	
	'基本発注先の設定判断
	if isnull(aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOCD,xMeisaiIndex)) then
		xKihonSentakuGazoPath = P_CON_IMG_BTN_SENTAKU
		xKihonSettei = 0
	elseif cstr(aparrMeisaiData(CON_KIHONHACHUSAKIEIGYOSYOCD,xMeisaiIndex)) = cstr(aparrMeisaiData(CON_TORIHIKIEIGYOSYOCD,xMeisaiIndex)) then
		xClassField = "TdKihonSettei"
		xKihonSentakuGazoPath = P_CON_IMG_BTN_KAIJO
		xKihonSettei = 1
		xTorihikiSetteiCheck    = "checked"		'基本設定の場合は、取引設定チェックボックスチェックかつ制御不可
		xTorihikiSetteiDisabled = " disabled"	'基本設定の場合は、取引設定チェックボックスチェックかつ制御不可
		xStyleField = "style='display:block;'"
	else
		xKihonSentakuGazoPath = P_CON_IMG_BTN_SENTAKU
		xKihonSettei = 0
	end if
	
	%>
	<%if cstr(xBackShiiresaki) <> cstr(aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)) then%>
	<%'仕入先ヘッダー%>
				<tr>
					<td class="cell_break_level1" colspan="15">
						<span>
						&nbsp;
						</span>
					</td>
				</tr>
	<%end if%>
				<tr>
					<%'発注締日%>
					<%for xIdx = 0 to 6%>
						<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>" width="<%=xWidthHachubi%>px">
							<span id="idSpanDispHachubiDispSettei_<%=xMeisaiIndex%>_<%=xIdx%>" class="clsSpanHachubiDisp<%=xIdx%>"><%=asGetHachuShimebiDisp(cint(aparrMeisaiData(CON_NOHINREADTIME + xIdx,xMeisaiIndex)),xIdx)%></span>
							<input type="hidden" id="idSelHachubiSettei_<%=xMeisaiIndex%>_<%=xIdx%>" class="clsSelHachubi<%=xIdx%>" value="<%=cint(aparrMeisaiData(CON_NOHINREADTIME + xIdx,xMeisaiIndex))%>">
						</td>
					<%next%>
					<%'発注締時間%>
					<%for xIdx = 0 to 6%>
						<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>" width="<%=xWidthHachujikan%>px">
							<%
							if aparrMeisaiData(CON_HACHUSHIMEJIKAN + xIdx,xMeisaiIndex) <> "" then
								xHachujikan =aparrMeisaiData(CON_HACHUSHIMEJIKAN + xIdx,xMeisaiIndex)
							else
								xHachujikan = " "
							end if
							%>
							<span id="idSpanDispHachujikanDispSettei_<%=xMeisaiIndex%>_<%=xIdx%>" class="clsSpanHachujikanDisp<%=xIdx%>"><%=xHachujikan%></span>
							<input type="hidden" id="idSelHachujikanSettei_<%=xMeisaiIndex%>_<%=xIdx%>" class="clsSelHachujikan<%=xIdx%>" value="<%=xHachujikan%>">
						</td>
					<%next%>
					<%'祝日発注納品%>
					<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>" width="<%=xWidthSyukujitusettei%>px">
						<span id="idSpanSyukujituSetteiDisp<%=xMeisaiIndex%>" class="clsSpanSyukujituSetteiDisp<%=xMeisaiIndex%>"><%=xRdoSyukujituSetteiDisp%></span>
						<input type="hidden" id="idRdoSyukujituSettei<%=xMeisaiIndex%>" class="clsSyukujituSettei<%=xMeisaiIndex%>" value="<%=cint(aparrMeisaiData(CON_SYUKUJITUJUTYUHAISOFLAG,xMeisaiIndex))%>">
					</td>
				</tr>
	
	<%xBackShiiresaki = aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)%>
	<input type="hidden" id="idhidShiiresakiCD_<%=xMeisaiIndex%>"     class="clshidShiiresakiCD"      value="<%=aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)%>">
	<input type="hidden" id="idhidEigyosyoCD_<%=xMeisaiIndex%>"       class="clshidEigyosyoCD"        value="<%=aparrMeisaiData(CON_TORIHIKIEIGYOSYOCD,xMeisaiIndex)%>">
	<input type="hidden" id="idhidMeisaiGyoNo_<%=xMeisaiIndex%>"      class="clsMeisaiGyoNo"          value="<%=aparrMeisaiData(CON_GYOBANGO,xMeisaiIndex)%>">
	<input type="hidden" id="idhidMeisaiChangeFlag_<%=xMeisaiIndex%>" class="clsMeisaiChangeFlag"     value="<%=aparrMeisaiData(CON_TORIHIKISETTEIHENKOFLAG,xMeisaiIndex)%>">
<%next%>
	<input type="hidden" id="hidMeisaiDataCount"            value="<%=ubound(aparrMeisaiData,2) + 1%>">
	<input type="hidden" id="hidHyojiGyosu"                 value="<%=xHyojiGyosu%>">
	<input type="hidden" id="hidMeisaiHyojiGyosu"           value="<%=xMeisaiHyojiGyosu%>">
	<input type="hidden" id="hidShiiresakiHeaderHyojiGyosu" value="<%=xShiiresakiHeaderHyojiGyosu%>">
	<input type="hidden" id="hidScrollTop"                  value="<%=apintScrollTop%>">
			</table>
		</div>
		</td>
	</tr>
</table>
</div>
<script type="text/javascript">
<!--
	<%'スクロール調整%>
	asScrollHeightControl()
	<%'%スクロール位置調整（基本発注先押下時のみの機能）%>
	$("#divLeftColumn").scrollTop(<%=apintScrollTop%>)
	$("#divMeisaiScroll").scrollTop(<%=apintScrollTop%>)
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
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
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
<br>
<div id="divMeisaiResultPage" class="">
    <table class="tbl_radius tbl_shadow" style="width:1106px;">
        <tr>
			<td width="150px" nowrap>
				<table>
					<tr>
						<td width="45px">
							<div class="cell_field_Torihikinasi" style="height:26px">&nbsp;</div>
						</td>
						<td>
							・・・取引設定無し
						</td>
					</tr>
				</table>
			</td>
			<td width="10px">
				&nbsp;
			</td>
			<%If apintSetteiTaisyoKbn = P_CON_SHORI_MODE_HACHU Then%>
			<td width="140px" nowrap>
				<table>
					<tr>
						<td width="45px">
							<div class="TdKihonSettei" style="height:26px">&nbsp;</div>
						</td>
						<td>
							・・・基本発注先
						</td>
					</tr>
				</table>
			</td>
			<%end if%>
			<td width="50px">
				&nbsp;
			</td>
			<td width="10px">
				&nbsp;
			</td>
	        <td width="45px">
		        <img src="<% = P_CON_IMG_BTN_PAGE_PREV_UPDATE %>" id="imgMeisai_PagePrevUpdate" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="更新して前ページに戻る" title="更新して前ページに戻る"
		         onclick="if (afAskUpd()){asPageMove_Meisai(this);}" />
	        </td>
	        <td width="45px">
		        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
		         onclick="asPageMove_Meisai(this);" />
	        </td>
	        <td width="45px">
		        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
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
		        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
		         onclick="asPageMove_Meisai(this);" />
	        </td>
	        <td width="45px">
		        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
		         onclick="asPageMove_Meisai(this);" />
	        </td>
	        <td width="45px">
		        <img src="<% = P_CON_IMG_BTN_PAGE_NEXT_UPDATE %>" id="imgMeisai_PageNextUpdate" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="更新して次ページに進む" title="更新して次ページに進む"
		         onclick="if (afAskUpd()){asPageMove_Meisai(this);}" />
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
<input type="hidden" id="intMeisai_RcdCount"     value="<%=apintRcdCount%>">
<input type="hidden" id="hidMeisai_RcdNumber"     value="<% = aplngRcdNumber %>" />
<input type="hidden" id="hidMeisai_PageMax"       value="<% = xPageMax %>" />

<input type="hidden" id="hidstrWkCreateDateTime"  value="<% = apstrWkCreateDateTime %>" />
<input type="hidden" id="hidSetteiTaisyoKbn"      value="<% = apintSetteiTaisyoKbn %>" />

<input type="hidden" id="hidSelMeisaiRow"/>
</div>
<%
end sub
%>
<%
Sub asCreateHtml_Meisai_Search_Shiire()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Shiire()
'*  機能概要    : 明細検索結果画面(発注先仕入先⇒自社)のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	'■ワーク取得データ
	Const CON_GYOBANGO          			= 0
	Const CON_TORIHIKISHIIRESAKICD         	= 1
	Const CON_TORIHIKIEIGYOSYOCD          	= 2
	Const CON_HYOJITORIHIKISHIIRESAKICD     = 3
	Const CON_TORIHIKISHIIRESAKIMEI         = 4
	Const CON_TORIHIKIEIGYOSYOMEI          	= 5
	Const CON_TORIHIKISETTEIFLAG          	= 6
	Const CON_SOSHINHOHOKUBUN          		= 7
	Const CON_KIHONHAISOSAKIHENKOFLAG       = 8
	Const CON_TORIHIKISETTEIHENKOFLAG       = 9
	Const CON_TORIHIKISETTEIDISABLEDFLAG    = 10
	
%>
<div id="divMeisaiResult">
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
%>
<div id="divMeisaiResultMeisaiHeader">
	<table class="tbl_radius tbl_shadow" cellpadding="0px" cellspacing="0px">
		<tr>
			<td>
				<table class="tbl_radius tbl_shadow" width="<%=xWidthHeader%>px;">
					<colgroup width="<%=xWidthTorihikiSettei%>"px></colgroup>
					<colgroup width="<%=xWidthEigyousyoNm%>"px></colgroup>
					<colgroup width="<%=xWidthHachusyoSoshinhoho%>"px></colgroup>
					<tr>
						<td class="cell_header cell_center" nowrap>
							取引設定
						</td>
						<td class="cell_header cell_center" nowrap>
							営業所名
						</td>
						<td class="cell_header cell_center" nowrap>
							受注確定書送信方法
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td>
			<div id="divMeisaiScroll" style="overflow:auto;height:287px;">
				<table class="tbl_radius tbl_shadow" width="<%=xWidthHeader%>px;">
					<colgroup width="<%=xWidthTorihikiSettei%>"px></colgroup>
					<colgroup width="<%=xWidthEigyousyoNm%>"px></colgroup>
					<colgroup width="<%=xWidthHachusyoSoshinhoho%>"px></colgroup>
<%
Dim xShiiresakiHeaderKihonSetteiDisp
Dim xShiiresakiKihonSettei
Dim xMeisaiIndex
Dim xBackShiiresaki
Dim xClassField
Dim xTorihikiSetteiCheck
Dim xTorihikiSetteiDisabled
Dim xStyleField					'画像/リスト表示・非表示
Dim xCheckboxDisabled
	
	xBackShiiresaki = ""

for xMeisaiIndex = 0 to ubound(aparrMeisaiData,2)

	'取引設定判断
	xTorihikiSetteiDisabled = ""
	xTorihikiSetteiCheck    = ""
	if cint(aparrMeisaiData(CON_TORIHIKISETTEIFLAG,xMeisaiIndex)) = 1 then
		xTorihikiSetteiCheck = "checked"
		xClassField = "TdMeisai"
		xStyleField = "style='display:block;'"
	else
		xClassField = "cell_field_Torihikinasi"
		xStyleField = "style='display:none;'"
	end if
	
	if cint(aparrMeisaiData(CON_TORIHIKISETTEIDISABLEDFLAG,xMeisaiIndex)) = 1 then
		xCheckboxDisabled = " disabled"
	else
		xCheckboxDisabled = ""
	end if
	
	%>
	<%if cstr(xBackShiiresaki) <> cstr(aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)) then%>
	<%'仕入先ヘッダー%>
				<tr>
					<td class="cell_break_level1" colspan="3">
						<span>
						<%=aparrMeisaiData(CON_HYOJITORIHIKISHIIRESAKICD,xMeisaiIndex)%>：<%=aparrMeisaiData(CON_TORIHIKISHIIRESAKIMEI,xMeisaiIndex)%>
						</span>
					</td>
				</tr>
	<%end if%>
				<tr>
					<%'取引設定%>
					<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>">
						<input type="checkbox" id="chkTorihikiSettei_<%=xMeisaiIndex%>" class="clsChkTorihikiSettei" <%=xTorihikiSetteiCheck%> <%=xTorihikiSetteiDisabled%> <%=xCheckboxDisabled%>  onclick="asChangeMeisai(<%=xMeisaiIndex%>);asChangeTorihikiSettei(<%=xMeisaiIndex%>)"/>
					</td>
					<%'営業所名%>
					<td class="<%=xClassField%> clsTdGyo<%=xMeisaiIndex%>">
						<%=aparrMeisaiData(CON_TORIHIKIEIGYOSYOMEI,xMeisaiIndex)%>
					</td>
					<%'受注確定書送信方法%>
					<td class="<%=xClassField%> cell_center clsTdGyo<%=xMeisaiIndex%>">
						<%if isnull(aparrMeisaiData(CON_SOSHINHOHOKUBUN,xMeisaiIndex)) then%>
							<select id="idSelHachuSoshinhoho_<%=xMeisaiIndex%>" class="sel_100per clsSelSoshinhoho" onchange="asChangeMeisai(<%=xMeisaiIndex%>)" <%=xStyleField%>>
						        <% For xIdx = 0 To UBound(aparrConstSoshinhohoShiire) %>
									<option value="<% = aparrConstSoshinhohoShiire(xIdx) %>"><% = aparrConstSoshinhohoShiireDisp(xIdx) %></option>
						        <% Next %>
							</select>
						<%else%>
							<select id="idSelHachuSoshinhoho_<%=xMeisaiIndex%>" class="sel_100per clsSelSoshinhoho" onchange="asChangeMeisai(<%=xMeisaiIndex%>)" <%=xStyleField%>>
						        <% For xIdx = 0 To UBound(aparrConstSoshinhohoShiire) %>
									<option value="<% = aparrConstSoshinhohoShiire(xIdx) %>" <% = cfCompareToSelected(cint(aparrMeisaiData(CON_SOSHINHOHOKUBUN,xMeisaiIndex)), aparrConstSoshinhohoShiire(xIdx)) %>><% = aparrConstSoshinhohoShiireDisp(xIdx) %></option>
						        <% Next %>
							</select>
						<%end if%>
					</td>
				</tr>
	<%xBackShiiresaki = aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)%>
				<input type="hidden" id="idhidShiiresakiCD_<%=xMeisaiIndex%>"     class="clshidShiiresakiCD"      value="<%=aparrMeisaiData(CON_TORIHIKISHIIRESAKICD,xMeisaiIndex)%>">
				<input type="hidden" id="idhidEigyosyoCD_<%=xMeisaiIndex%>"       class="clshidEigyosyoCD"        value="<%=aparrMeisaiData(CON_TORIHIKIEIGYOSYOCD,xMeisaiIndex)%>">
				<input type="hidden" id="idhidMeisaiGyoNo_<%=xMeisaiIndex%>"      class="clsMeisaiGyoNo"          value="<%=aparrMeisaiData(CON_GYOBANGO,xMeisaiIndex)%>">
				<input type="hidden" id="idhidMeisaiChangeFlag_<%=xMeisaiIndex%>" class="clsMeisaiChangeFlag"     value="<%=aparrMeisaiData(CON_TORIHIKISETTEIHENKOFLAG,xMeisaiIndex)%>">
<%next%>
				<input type="hidden" id="hidMeisaiDataCount"         value="<%=ubound(aparrMeisaiData,2) + 1%>">
			</table>
		</div>
		</td>
	</tr>
</table>
</div>
</div>
<div id="divMeisaiUpdate"></div>
<%

	'JavaScript呼び出し処理
	call asCreateJavascriptHtml_MeisaiAjax
	%>
<script type="text/javascript">
<!--
	<%'スクロール調整%>
	asScrollHeightControl();
	
// -->
</script>
<%
End Sub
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
<%
Sub asCreateHtml_UpdateResultPageMove()
'************************************************************************
'*  関数名      : Sub asCreateHtml_UpdateResult()
'*  機能概要    : 更新結果画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.6.24 新規作成 by tamura
'************************************************************************
Dim xIdx
Dim xMsgHeight
if apintMishimeShiiresakiDataCount > 0 then

	xMsgHeight = 40 + (apintMishimeShiiresakiDataCount * 12)
%>
<br>
<div id="idResultMessageBlock">
	<table style="width:1106px;">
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
	</table>
	<input type="hidden" id="hidShimeDataAlertMsg" value="<%=xMsgHeight%>">
</div>
<%
end if
end sub
%>
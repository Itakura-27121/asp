<!-- meisaiLoad_meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : meisaiLoad_meisai_html.asp
'*  機能概要    : 明細画面表示
'*  備考        : 旧：meisai_ajax_search_html.asp ＆ report_html.asp
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 レスポンス改善対応等 by 吉村
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*  			: Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Function asCreateHtml_Meisai_Search() 
'*  機能概要    : 検索結果明細画面
'*  引数        : xReturnCode：返却コード
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 レスポンス改善対応等 by 吉村
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'************************************************************************

'--------------------------------------------------
' ページ遷移部
'--------------------------------------------------
	Dim xRcdNumber			'データレコード位置
	Dim xSearchResult		'データ検索結果
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xNohinDay			'納品日
	Dim xDispDay			'表示納品日
	Dim xHaisoBumonFlg		'配送部門フラグ(0:仕入先 1:配送部門)
	Dim xMeisaiTrClass		'明細行単位のクラス（仕入先：青 配送部門：緑）
	Dim xHachuJokyoClass	'発注状況部のクラス
    Dim xintHachuCommentColDispFlg  '発注コメント項目表示
	
	Dim xShiiresakiCDWidth
	Dim xShiiresakiMeiWidth
	Dim xSentakuWidth
	Dim xHaisoPatternWidth
	Dim xShimeJikanWidth
	Dim xKensuWidth
	Dim xKingakuWidth
	Dim xNouhinbiWidth
	Dim xHachuCommentWidth
	Dim xDivWidth1			'テーブル幅
	Dim xDivWidth2			'スクロール付きテーブル幅
	

	xSearchResult = apintMeisai_SqlResult
	
	' 現在ページ
	xPage = aplngRcdNumber/aplngDisplayCount + 1
	' 総ページ数
	xPageMax = (apintRcdCount + aplngDisplayCount - 1) \ aplngDisplayCount
	' ボタン表示制御
	If xSearchResult = BUTTON_BACK Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xSearchResult = BUTTON_NEXT Or xSearchResult = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
	
    xintHachuCommentColDispFlg = 0
    If apintReqZenBumonFlag <> 1 Then
        For xIdx = 0 To Ubound(aparrMeisaiData,2)
            If CLng(aparrMeisaiData(CON_HACHUCOMMENTUSEFLG,xIdx)) = 1 And CLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xIdx)) = P_CON_TUIKAHAISO_KUBUN_NORMAL Then
                xintHachuCommentColDispFlg = 1
                Exit For
            End If
        Next
    End If
	
	'幅調整
	Select Case cfGetDeviceTypeWithoutOS()
		Case G_CON_DEVICE_PC
			xShiiresakiCDWidth  = "65px"
			xShiiresakiMeiWidth = "195px"
			xSentakuWidth       = "20px"
			xHaisoPatternWidth  = "133px"
			xShimeJikanWidth    = "40px"
			xKensuWidth         = "30px"
			xKingakuWidth       = "70px"
			xNouhinbiWidth      = "40px"
			xHachuCommentWidth  = "58px"
			if xintHachuCommentColDispFlg = 1 then
				xDivWidth1           = "1108px"
				xDivWidth2           = "1108px"
			else
				xDivWidth1           = "1039px"
				xDivWidth2           = "1039px"
			end if
		Case G_CON_DEVICE_TABLET
			xSentakuWidth       = "55px"
			xHaisoPatternWidth  = "*"
			xShimeJikanWidth    = "55px"
			xNouhinbiWidth      = "55px"
			xHachuCommentWidth  = "55px"
			
		Case G_CON_DEVICE_SMARTPHONE
	End Select
%>

<div id="divHachuJyokyoItiranKensaku"  style="width:<%=xDivWidth1%>">
<form action="default.asp" method="post" name="frmKoushin" target="_top">

<%Select Case cfGetDeviceTypeWithoutOS()%>
<%Case G_CON_DEVICE_PC%>
<%'■■■PC■■■%>
    <div id="divMeisaiPageButtons" class="FixedArea">
	    <table>
	        <tr>
				<td class="cell_left" width="180px">
					<table width="100%">
					<tr>
						<td class="cell_center" width="50%"><img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgMenuMeisai_SelectAll" class="img_button" alt="全選択" onclick="$('.clschkSentakuEnabled').attr('checked','checked');" /></td>
						<td class="cell_center" width="50%"><img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgMenuMeisai_SelectAllCancel" class="img_button" alt="全選択解除" onclick="$('.clschkSentakuEnabled').removeAttr('checked');" /></td>
					</tr>
					</table>
				</td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			         onclick="asReDisplay_MeisaiSearch(this);" />
		        </td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			         onclick="asReDisplay_MeisaiSearch(this);" />
		        </td>
		        <td width="140px" class="cell_right">
                    <select id="selMeisai_Page" class="selNum4" style="vertical-align:middle;" onchange="asReDisplay_MeisaiSearch(this);">
			        <%	For xIdx = 1 To xPageMax %>
				        <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
			        <%	Next %>
			        </select>
			        /<% = xPageMax %>ページ
		        </td>
		        <td width="60px" class="cell_left">
			        （<%=apintRcdCount%>件）
		        </td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			         onclick="asReDisplay_MeisaiSearch(this);" />
		        </td>
		        <td width="45px">
			        <img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			         onclick="asReDisplay_MeisaiSearch(this);" />
		        </td>
		        <td width="250px" class="cell_right">
			        表示件数
			        <select id="selMeisai_MaxCount" class="selNum3" onchange="asReDisplay_MeisaiSearch(this);">
			        <% For xIdx = 0 To UBound(aparrMaxCount) %>
				        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(aplngDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			        <% Next %>
			        </select>
			        件
		        </td>
                <td></td>
                <td class="cell_right">
                    &nbsp;
                </td>
                <td class="cell_right">
                    <img src="<% = G_CON_IMG_BTN_SCREEN_DESCRIPTION %>" id="imgGazosetsumei" class="img_button" alt="画面説明" />
                </td>
	        </tr>
	    </table>
    </div>
<%Case G_CON_DEVICE_TABLET%>
<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
<%Case G_CON_DEVICE_SMARTPHONE%>
<%'■■■ｽﾏﾎ■■■%>
<%End Select%>
	<input type="hidden" id="hidMeisai_PageMax"       value="<% = xPageMax %>" />
	<input type="hidden" id="hidMeisai_RcdNumber"     value="<% = aplngRcdNumber %>" />
    
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<%Select Case cfGetDeviceTypeWithoutOS()%>
<%Case G_CON_DEVICE_PC%>
<%'■■■PC■■■%>
	<div id="divMeisaiHeader" class="FixedArea">
    <table class="tbl_radius tbl_shadow tbl_border" style="width:<%=xDivWidth1%>;">
    <!--明細ヘッダ-->
	        <tr>
	            <td class="meisai_cell_header cell_center" nowrap rowspan="2" width='<%=xShiiresakiCDWidth%>'>
	                <span>仕入先ｺｰﾄﾞ</span>
	            </td>
	            <td class="meisai_cell_header cell_center" rowspan="2" width='<%=xShiiresakiMeiWidth%>'>
	                <span>仕入先名</span>
	            </td>
	            <td class="meisai_cell_header cell_center" rowspan="2" width='<%=xSentakuWidth%>'>
	                <span>選<br>択</span>
	            </td>
	            <td class="meisai_cell_header cell_center" rowspan="2" width='<%=xHaisoPatternWidth%>'>
	                <span>配送ﾊﾟﾀｰﾝ名</span>
	            </td>
	            <td class="meisai_cell_header cell_center" rowspan="2" width='<%=xShimeJikanWidth%>'>
	                <span>締時間</span>
	            </td>
	            <td class="meisai_cell_header cell_center" colspan="2">
	                <span>発注未確定分</span>
	            </td>
	            <td class="meisai_cell_header cell_center" colspan="8">
	                <span>発注状況</span>
	            </td>
	            <%if xintHachuCommentColDispFlg = 1 then%>
	            <td class="meisai_cell_header cell_center" rowspan="2" width='<%=xHachuCommentWidth%>'>
	                <span>発注<br>ｺﾒﾝﾄ</span>
	            </td>
	            <%end if%>
	        </tr>
	        <tr>
	            <td class="meisai_cell_header cell_center" width='<%=xKensuWidth%>'>
	                <span>件数</span>
	            </td>
	            <td class="meisai_cell_header cell_center" width='<%=xKingakuWidth%>'>
	                <span>金額</span>
	            </td>
	            <%for xIdx = 0 to 7%>
		            <td class="meisai_cell_header cell_center" width='<%=xNouhinbiWidth%>'><%=afSetDateHtml(apstrBaseDay,xIdx)%></td>
	            <%next%>
	        </tr>
    </table>
    </div>
<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
	Dim xMeisaiIndex
	Dim xBeforeShiiresakiCd
	Dim xSentakuDisp
	Dim xSentakuClass
	Dim xDispShiiresakiCd
	
	xBeforeShiiresakiCd = ""
%>
	<div id="divMeisaiMain" style="width: <%=xDivWidth2%>;overflow:auto; margin-left:0px; padding:0px; text-align:left;">
	<table class="tbl_radius tbl_shadow tbl_border" id='idMeisaiTable'>
        <tbody id='idMeisaitbody'>
		<%For xMeisaiIndex = 0 To Ubound(aparrMeisaiData,2)%>
        	<%'仕入先or配送部門
        	call afSetShiiresakiHaisoSettei(xMeisaiIndex,xHaisoBumonFlg,xMeisaiTrClass,xDispShiiresakiCd)
        	%>
        	<tr>
            	<%if xBeforeShiiresakiCd <> (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)),4))  then%>
		            <td class="<%=xMeisaiTrClass%> cell_right" rowspan="<%=aparrMeisaiData(CON_HAISOKENSU,xMeisaiIndex)%>" width='<%=xShiiresakiCDWidth%>'>
		                <span><%=xDispShiiresakiCd%></span>
		            </td>
		            <td class="<%=xMeisaiTrClass%> cell_left" rowspan="<%=aparrMeisaiData(CON_HAISOKENSU,xMeisaiIndex)%>" width='<%=xShiiresakiMeiWidth%>'>
		                <span><%=aparrMeisaiData(CON_SHIIRESAKIMEI,xMeisaiIndex)%></span>
		            </td>
	            <%end if%>
				<%'選択%>
				<%=afSetSentakuHTML(aparrMeisaiData(CON_SENTAKU,xMeisaiIndex) ,xMeisaiTrClass)%>
	            <td class="<%=xMeisaiTrClass%> cell_left" width='<%=xHaisoPatternWidth%>'>
	                <%If xMeisaiIndex = 0 And cfTryCLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex),0) = P_CON_TUIKAHAISO_KUBUN_ADDITIONAL Then
	                 '1行目が追加配送情報の場合は通常の配送ﾊﾟﾀｰﾝ名も表示する%>
	                    <span>　即受追加（<%=aparrMeisaiData(CON_HAISOPATTERNMEI_NORMAL,xMeisaiIndex)%>）</span>
	                <%Else %>
	                    <span><%=aparrMeisaiData(CON_HAISOPATTERNMEI,xMeisaiIndex)%></span>
	                <%End If %>
	            </td>
	            <td class="<%=xMeisaiTrClass%> cell_center" width='<%=xShimeJikanWidth%>'>
	                <span><%=aparrMeisaiData(CON_SHIMEJIKAN,xMeisaiIndex)%></span>
	            </td>
	            <%If xMeisaiIndex = 0 Or cfTryCLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex),0) = P_CON_TUIKAHAISO_KUBUN_NORMAL Then
	                '1行目 OR 通常配送設定時のみ%>
	                <%'件数'%>
	                <td class="<%=xMeisaiTrClass%> cell_right" rowspan="<%=aparrMeisaiData(CON_TUIKAHAISO_CNT,xMeisaiIndex)%>" width='<%=xKensuWidth%>'>
	                    <span><%=cfCommaEditing(aparrMeisaiData(CON_KENSU,xMeisaiIndex),0)%></span>
	                </td>
	                <%'金額'%>
	                <td class="<%=xMeisaiTrClass%> cell_right" rowspan="<%=aparrMeisaiData(CON_TUIKAHAISO_CNT,xMeisaiIndex)%>" width='<%=xKingakuWidth%>'>
	                    <span><%=cfCommaEditing(aparrMeisaiData(CON_KINGAKU,xMeisaiIndex),0)%></span>
	                </td>
	            <%End If %>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_0,xMeisaiIndex),0,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_0,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_1,xMeisaiIndex),1,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_1,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_2,xMeisaiIndex),2,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_2,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_3,xMeisaiIndex),3,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_3,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_4,xMeisaiIndex),4,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_4,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_5,xMeisaiIndex),5,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_5,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_6,xMeisaiIndex),6,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_6,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_7,xMeisaiIndex),7,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_7,xMeisaiIndex))%>

	            <%if xintHachuCommentColDispFlg = 1 then%>
	            <td class="<%=xMeisaiTrClass%> cell_center" width='<%=xHachuCommentWidth%>'>
	            	<%if CLng(aparrMeisaiData(CON_HACHUCOMMENTUSEFLG,xMeisaiIndex)) = 1 And CLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex)) = P_CON_TUIKAHAISO_KUBUN_NORMAL then%>
	                	<img src="<% = G_CON_IMG_BTN_NYURYOKU_ORANGE %>" id="imgNyuryoku" name="imgNyuryoku" class="img_button" alt="発注コメント入力" onclick="asCommentSearch(0,<%=aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)%>,'<%=aparrMeisaiData(CON_SHIIRESAKIMEI,xMeisaiIndex)%>',<%=aparrMeisaiData(CON_HAISOPATTERNCD,xMeisaiIndex)%>,'<%=aparrMeisaiData(CON_HAISOPATTERNMEI,xMeisaiIndex)%>');" />
	                <%else%>
	                	&nbsp;
	                <%end if%>
	            </td>
	            <%end if%>
	            <%
	            xBeforeShiiresakiCd = (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)),4))
	            %>
				<input type="hidden" class="clshidShiiresakiCD" value="<%=aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)%>"/>
				<input type="hidden" class="clshidHaisoBumonCD" value="<%=aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)%>"/>
				<input type="hidden" class="clshidHaisoPatternCD" value="<%=aparrMeisaiData(CON_HAISOPATTERNCD,xMeisaiIndex)%>"/>
	            <input type="hidden" class="clshidTuikaHaisoKubun" value="<%=aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex)%>"/>
			</tr>
		<% Next %>
        </tbody>
	</table>
	</div>
	
<%Case G_CON_DEVICE_TABLET%>
<%'■■■ﾀﾌﾞﾚｯﾄ■■■%>
		<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
		<%'▼検索▼▼%>
		<%'▼全選択/全選択解除▼▼%>
		<tr>
			<td>
				<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td align="left">
						<table align="left" border="0">
						<tr>
							<td align="left">
								<input type="button" name="btnAllCheck" value="全選択" style="width:75px; height:30px;" onclick="$('.clschkSentakuEnabled').attr('checked','checked');">
							</td>
							<td align="left">
								<input type="button" name="btnAllCancel" value="選択解除" style="width:85px; height:30px;" onclick="$('.clschkSentakuEnabled').removeAttr('checked');">
							</td>
						</tr>
						</table>
						</td>
						<td align="right">
						    <table width="120px" class="tblPageInfoBtn" id="imgGazosetsumei" align="right">
                            <tr>
                                <td nowrap align="center" valign="middle">画面説明</td>
                            </tr>
                            </table>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr><td class="buttonsAfter">&nbsp;</td></tr>
		
<%'▼仕入先データ▼▼%>
<%
'初期値セット
xSentakuDisp = ""
xBeforeShiiresakiCd = ""
	
For xMeisaiIndex = 0 To Ubound(aparrMeisaiData,2)
	
	'仕入先or配送部門
    call afSetShiiresakiHaisoSettei(xMeisaiIndex,xHaisoBumonFlg,xMeisaiTrClass,xDispShiiresakiCd)
	%>
	
    <%if xBeforeShiiresakiCd <> (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)),4))  then%>
	<%'*** 仕入先ヘッダー ***********************%>
		<%If xMeisaiIndex <> 0 Then%>
					</table>
				</td>
			</tr>
			</table>
		</td>
		</tr>
		<tr><td>&nbsp;</td></tr>
		<%End If%>
		<tr>
			<td>
			<table width="100%" class="tbl_radius shiireTbl" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td class="title">
					<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr height="50%">
							<!--仕入先CD or 配送部門CD-->
						<td height="50%" align="left" valign="middle" class="FontLarge"><%=xDispShiiresakiCd%></td>
						<td nowrap align="rignt" valign="middle" rowspan="2">
							<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="padding:0px;margin:0px;">
							<tr>
								<td nowrap align="right" width="100%" valign="middle" class="FontSmall">未確定分</td>
							</tr>
							<tr>
							<!--件数-->
								<td nowrap align="right" width="100%" valign="middle" class="FontLarge"><%=aparrMeisaiData(CON_KENSU,xMeisaiIndex)%>件</td>
							</tr>
							<tr>
							<!--金額-->
								<td nowrap align="right" width="100%" valign="middle" class="FontLarge">￥<%=FormatNumber(aparrMeisaiData(CON_KINGAKU,xMeisaiIndex),False,True,False,True)%></td>
							</tr>
							</table>
						</td>
					</tr>
					<tr height="50%">
							<!--仕入先名-->
						<td align="left" valign="top" class="FontLarge"><%=aparrMeisaiData(CON_SHIIRESAKIMEI,xMeisaiIndex)%></td>
					</tr>
					</table>
				</td>
			</tr>
			
	<%'*** 配送パターンヘッダー ***********************%>
			<tr>
				<td class="pattern">			
					<table width="100%" class="tbl_radius DateTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
					<tr class="DateTitle" style="color:white; white-space:nowrap;" align="center" valign="middle" >
						<td width='<%=xSentakuWidth%>'>選択</td>
						<td width='<%=xHaisoPatternWidth%>'>配送パターン名</td>
						<td width='<%=xShimeJikanWidth%>'>締時間</td>
			            <%for xIdx = 0 to 7%>
				            <td class="cell_center" width='<%=xNouhinbiWidth%>'><%=afSetDateHtml(apstrBaseDay,xIdx)%></td>
			            <%next%>
						<%if xintHachuCommentColDispFlg = 1 then%>
							<td width='<%=xHachuCommentWidth%>' nowrap>
								発注<br>コメント</td>
						<%end if%>
					</tr>

	<%End If%>
			
	<%'*** 配送パターン明細 ***********************%>
					<tr>
						<!--チェックボックス-->
						<%=afSetSentakuHTML(aparrMeisaiData(CON_SENTAKU,xMeisaiIndex) ,xMeisaiTrClass)%>
						<!--配送パターン名-->
						<%If xMeisaiIndex = 0 And cfTryCLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex),0) = P_CON_TUIKAHAISO_KUBUN_ADDITIONAL Then
	                     '1行目が追加配送情報の場合は通常の配送ﾊﾟﾀｰﾝ名も表示する%>
	                        <td align="left" valign="middle">　即受追加（<%=aparrMeisaiData(CON_HAISOPATTERNMEI_NORMAL,xMeisaiIndex)%>）</td>
	                    <%Else %>
	                        <td align="left" valign="middle"><%=aparrMeisaiData(CON_HAISOPATTERNMEI,xMeisaiIndex)%></td>
	                    <%End If %>
						<!--締時間-->
						<td align="center" valign="middle"><%=aparrMeisaiData(CON_SHIMEJIKAN,xMeisaiIndex)%></td>
						<!--納品日-->
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_0,xMeisaiIndex),0,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_0,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_1,xMeisaiIndex),1,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_1,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_2,xMeisaiIndex),2,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_2,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_3,xMeisaiIndex),3,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_3,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_4,xMeisaiIndex),4,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_4,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_5,xMeisaiIndex),5,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_5,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_6,xMeisaiIndex),6,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_6,xMeisaiIndex))%>
						<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_7,xMeisaiIndex),7,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_7,xMeisaiIndex))%>
						

						<%if xintHachuCommentColDispFlg = 1 then%>
							<td NOWRAP align="center">
	            				<%if CLng(aparrMeisaiData(CON_HACHUCOMMENTUSEFLG,xMeisaiIndex)) = 1 And CLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex)) = P_CON_TUIKAHAISO_KUBUN_NORMAL then%>
								    <table width="100%" class="tblCommentBtn" onclick="asCommentSearch(0,<%=aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)%>,'<%=aparrMeisaiData(CON_SHIIRESAKIMEI,xMeisaiIndex)%>',<%=aparrMeisaiData(CON_HAISOPATTERNCD,xMeisaiIndex)%>,'<%=aparrMeisaiData(CON_HAISOPATTERNMEI,xMeisaiIndex)%>');">
								    <tr>
								        <td align="center" valign="middle">入力</td>
								    </tr>
								    </table>
								<%else%>
									&nbsp;
								<%end if%>
							</td>
						<%end if%>
						
					</tr>
	            <%
	            xBeforeShiiresakiCd = (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)),4))
	            %>
				<input type="hidden" name="lngShiiresakiCDCsv"   class="clshidShiiresakiCD"   value="<%=aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)%>"/>
				<input type="hidden" name="lngHaisoBumonCDCsv"   class="clshidHaisoBumonCD"   value="<%=aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)%>"/>
				<input type="hidden" name="intHaisoPatternCDCsv" class="clshidHaisoPatternCD" value="<%=aparrMeisaiData(CON_HAISOPATTERNCD,xMeisaiIndex)%>"/>
				<input type="hidden" name="intTuikaHaisoKubunCsv" class="clshidTuikaHaisoKubun" value="<%=aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex)%>"/>
<%Next%>
					</table>
				</td>
			</tr>
			</table>
		<tr><td>&nbsp;</td></tr>		
		
		</table>


	<%'◆フッター部分◆◆◆◆◆◆◆◆
%>
	<footer class="global-footer">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
	    <tr>
	        <td width="5%">
	        </td>
	        <td align="left" width="40%"><input type='button' value='前のデータ' class='btnPageChange' style="visibility:<% = xVisibleBtnPrev %>;" name='imgMeisai_PagePrev' id='imgMeisai_PagePrev' onclick="asReDisplay_MeisaiSearch(this);"></td>
	        <td align="center" width="*">
	            <span class="PageNumber"><%=xPage%>/<%=xPageMax%></span>
	        </td>
	        <td align="right" width="40%"><input type='button' value='次のデータ' class='btnPageChange' style="visibility:<% = xVisibleBtnNext %>;" name='imgMeisai_PageNext' id='imgMeisai_PageNext' onclick="asReDisplay_MeisaiSearch(this);"></td>
	        <td width="5%">
	        </td>
	    </tr>
	    </table>
	</footer>
	
<%Case G_CON_DEVICE_SMARTPHONE%>
<%'■■■ｽﾏﾎ■■■%>
		<table width="95%" align="center" border="0" cellspacing="0" cellpadding="0">
		<%'▼全選択/全選択解除▼▼%>
		<tr>
			<td>
				<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td align="left">
							<input type="button" name="btnAllCheck" value="全選択" style="width:75px; height:30px;" onclick="$('.clschkSentakuEnabled').attr('checked','checked');">
						</td>
						<td align="left">
							<input type="button" name="btnAllCancel" value="選択解除" style="width:85px; height:30px;" onclick="$('.clschkSentakuEnabled').removeAttr('checked');">
						</td>
						<td align="right">
						    <table width="120px" class="tblPageInfoBtn" id="imgGazosetsumei" align="right">
                            <tr>
                                <td nowrap align="center" valign="middle">画面説明</td>
                            </tr>
                            </table>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr><td class="buttonsAfter">&nbsp;</td></tr>
<%'▼仕入先データ▼▼%>
<%For xMeisaiIndex = 0 To Ubound(aparrMeisaiData,2)%>	
	<%'仕入先or配送部門
	call afSetShiiresakiHaisoSettei(xMeisaiIndex,xHaisoBumonFlg,xMeisaiTrClass,xDispShiiresakiCd)	
	%>
	<%if xBeforeShiiresakiCd <> (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)),4))  then%>
	<%'*** 仕入先ヘッダー ***********************%>
		<%If xMeisaiIndex <> 0 Then%>
			</table>
		</td>
		</tr>
		<tr><td>&nbsp;</td></tr>
		<%End If%>
		<tr>
			<td>
			<table width="100%" class="tbl_radius shiireTbl" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td class="title">
					<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr height="50%">
							<!--仕入先CD or 配送部門CD-->
						<td height="50%" align="left" valign="middle" class="FontLarge"><%=xDispShiiresakiCd%></td>
						<td nowrap align="rignt" valign="middle" rowspan="2">
							<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="padding:0px;margin:0px;">
							<tr>
								<td nowrap align="right" width="100%" valign="middle" class="FontSmall">未確定分</td>
							</tr>
							<tr>
							<!--件数-->
								<td nowrap align="right" width="100%" valign="middle" class="FontLarge"><%=aparrMeisaiData(CON_KENSU,xMeisaiIndex)%>件</td>
							</tr>
							<tr>
							<!--金額-->
								<td nowrap align="right" width="100%" valign="middle" class="FontLarge">￥<%=FormatNumber(aparrMeisaiData(CON_KINGAKU,xMeisaiIndex),False,True,False,True)%></td>
							</tr>
							</table>
						</td>
					</tr>
					<tr height="50%">
							<!--仕入先名-->
						<td align="left" valign="top" class="FontLarge"><%=aparrMeisaiData(CON_SHIIRESAKIMEI,xMeisaiIndex)%></td>
					</tr>
					</table>
				</td>
			</tr>
			
	<%End If%>
			
	<%'*** 配送パターン明細 ***********************%>
			<tr>
				<td class="pattern">
					<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<!--チェックボックス-->
						<%=afSetSentakuHTML(aparrMeisaiData(CON_SENTAKU,xMeisaiIndex) ,xMeisaiTrClass)%>
						<td nowrap class="FontSmall">配送パターン名</td>
						<td align="center" class="FontSmall">締時間</td>
						<td width="80px" rowspan="2" NOWRAP align="right">
						
						<%if xintHachuCommentColDispFlg = 1 then%>
							<%if CLng(aparrMeisaiData(CON_HACHUCOMMENTUSEFLG,xMeisaiIndex)) = 1 And CLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex)) = P_CON_TUIKAHAISO_KUBUN_NORMAL then%>
								<table width="100%" class="tblSearchBtn command_radius" onclick="asCommentSearch(0,<%=aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)%>,'<%=aparrMeisaiData(CON_SHIIRESAKIMEI,xMeisaiIndex)%>',<%=aparrMeisaiData(CON_HAISOPATTERNCD,xMeisaiIndex)%>,'<%=aparrMeisaiData(CON_HAISOPATTERNMEI,xMeisaiIndex)%>');">
								<tr>
								    <td align="center" valign="middle" class="inputHacchuComment">発注コメント入力</td>
								</tr>
								</table>
							<%else%>
								&nbsp;
							<%end if%>
						<%end if%>
						</td>
						
					</tr>
					<tr>
						<!--配送パターン名-->
						<%If cfTryCLng(aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex),0) = P_CON_TUIKAHAISO_KUBUN_ADDITIONAL Then
	                     '追加配送情報の場合は通常の配送ﾊﾟﾀｰﾝ名をカッコ書きで表示する（スマホの時のみ）%>
	                        <td class="FontLarge" width="*"><%=aparrMeisaiData(CON_HAISOPATTERNMEI_NORMAL,xMeisaiIndex)%><br>(即受追加)</td>
	                    <%Else %>
	                        <td class="FontLarge" width="*"><%=aparrMeisaiData(CON_HAISOPATTERNMEI,xMeisaiIndex)%></td>
	                    <%End If %>
						<!--締時間-->
						<td align="center" class="FontLarge" width="60px"><%=aparrMeisaiData(CON_SHIMEJIKAN,xMeisaiIndex)%></td>
					</tr>
					<tr>
						<td colspan="4">
						<!--納品日-->
						<table width="100%" class="tbl_radius DateTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
							<tr class="DateTitle" valign="middle" width="25%">
								<td align="center"><%=afSetDateHtml(apstrBaseDay,0)%></td>
								<td align="center"><%=afSetDateHtml(apstrBaseDay,1)%></td>
								<td align="center"><%=afSetDateHtml(apstrBaseDay,2)%></td>
								<td align="center"><%=afSetDateHtml(apstrBaseDay,3)%></td>
							</tr>
							<tr class="<%=xMeisaiTrClass%>" width="25%">
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_0,xMeisaiIndex),0,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_0,xMeisaiIndex))%>
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_1,xMeisaiIndex),1,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_1,xMeisaiIndex))%>
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_2,xMeisaiIndex),2,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_2,xMeisaiIndex))%>
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_3,xMeisaiIndex),3,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_3,xMeisaiIndex))%>
							</tr>
							<tr class="DateTitle" valign="middle" width="25%">
								<td align="center"><%=afSetDateHtml(apstrBaseDay,4)%></td>
								<td align="center"><%=afSetDateHtml(apstrBaseDay,5)%></td>
								<td align="center"><%=afSetDateHtml(apstrBaseDay,6)%></td>
								<td align="center"><%=afSetDateHtml(apstrBaseDay,7)%></td>
							</tr>
							<tr class="<%=xMeisaiTrClass%>" width="25%">
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_4,xMeisaiIndex),4,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_4,xMeisaiIndex))%>
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_5,xMeisaiIndex),5,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_5,xMeisaiIndex))%>
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_6,xMeisaiIndex),6,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_6,xMeisaiIndex))%>
								<%=afSetNouhin(aparrMeisaiData(CON_NOHINBI_7,xMeisaiIndex),7,xMeisaiIndex,aparrMeisaiData(CON_HACHUCOMMENT_7,xMeisaiIndex))%>
							</tr>
						</table>
						</td>
					</tr>
					</table>
				</td>
			</tr>
            <%
            xBeforeShiiresakiCd = (right("000000000" & cstr(aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)),9) & right("0000" & cstr(aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)),4))
            %>
			<input type="hidden" name="lngShiiresakiCDCsv"   class="clshidShiiresakiCD"   value="<%=aparrMeisaiData(CON_SHIIRESAKICD,xMeisaiIndex)%>"/>
			<input type="hidden" name="lngHaisoBumonCDCsv"   class="clshidHaisoBumonCD"   value="<%=aparrMeisaiData(CON_HAISOBUMONCD,xMeisaiIndex)%>"/>
			<input type="hidden" name="intHaisoPatternCDCsv" class="clshidHaisoPatternCD" value="<%=aparrMeisaiData(CON_HAISOPATTERNCD,xMeisaiIndex)%>"/>
			<input type="hidden" name="intTuikaHaisoKubunCsv" class="clshidTuikaHaisoKubun" value="<%=aparrMeisaiData(CON_TUIKAHAISOKUBUN,xMeisaiIndex)%>"/>
<%Next%>
			</table>
		<tr><td>&nbsp;</td></tr>		
		</table>		

	<%'◆フッター部分◆◆◆◆◆◆◆◆
%>
	<footer class="global-footer">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
	    <tr>
	        <td width="5%">
	        </td>
	        <td align="left" width="40%"><input type='button' value='前のデータ' class='btnPageChange' style="visibility:<% = xVisibleBtnPrev %>;" name='imgMeisai_PagePrev' id='imgMeisai_PagePrev' onclick="asReDisplay_MeisaiSearch(this);"></td>
	        <td align="center" width="*">
	            <span class="PageNumber"><%=xPage%>/<%=xPageMax%></span>
	        </td>
	        <td align="right" width="40%"><input type='button' value='次のデータ' class='btnPageChange' style="visibility:<% = xVisibleBtnNext %>;" name='imgMeisai_PageNext' id='imgMeisai_PageNext' onclick="asReDisplay_MeisaiSearch(this);"></td>
	        <td width="5%">
	        </td>
	    </tr>
	    </table>
	</footer>
<%End Select%>
	
	<input type="hidden" id="hidHachubi"                name="hidHachubi"                value="<%=apstrHachubi%>"/>
	<input type="hidden" id="hidWorkCreateDateTime"     name="hidWorkCreateDateTime"     value="<%=apstrReqWorkCreateDateTime_THF100%>"/>
	<input type="hidden" id="hidMeisaiDataCount"        name="hidMeisaiDataCount"        value="<%=Ubound(aparrMeisaiData,2) + 1%>"/>
	<input type="hidden" id="intHachuCommentColDispFlg" name="intHachuCommentColDispFlg" value="<%=xintHachuCommentColDispFlg%>"/>
	<input type="hidden" id="hidKitenYear"              name="hidKitenYear"              value="<%=cfRequestToCStr("hidKitenYear")%>"/>
	<input type="hidden" id="hidKitenMonth"             name="hidKitenMonth"             value="<%=cfRequestToCStr("hidKitenMonth")%>"/>
	<input type="hidden" id="hidKitenDay"               name="hidKitenDay"               value="<%=cfRequestToCStr("hidKitenDay")%>"/>
	<input type="hidden" id="hidTuikaHaisoDispFlg"      name="hidTuikaHaisoDispFlg"      value="<%=cfIIf(apblnShowTuikaHaisouDesc, 1, 0)%>"/>
</form>
<%
'******* 個別発注コメント入力フォーム(hiddenで持っていくデータ) ******************************************
'*************************************************************************************************
%>
	<form action="comment_ajax.asp" method="post" name="frmHattyuCommentSubwin" target="subWindow" onsubmit="return false">
		<input type="hidden" name="hidCommentLogName"            id="hidCommentLogName"            value="<% = apstrLogName %>">
		<input type="hidden" name="hidCommentTenpoCd"            id="hidCommentTenpoCd"            value="<% = apintReqTenpoCd %>">
		<input type="hidden" name="hidCommentTenpoMeisho"        id="hidCommentTenpoMeisho">
		<input type="hidden" name="hidCommentBumonCd"            id="hidCommentBumonCd"            value="<% = apintReqBumonCd %>">
		<input type="hidden" name="hidCommentBumonMeisho"        id="hidCommentBumonMeisho">
		<input type="hidden" name="lngCommentShiiresakiCD"       id="lngCommentShiiresakiCD">
		<input type="hidden" name="strCommentShiiresakiMeisho"   id="strCommentShiiresakiMeisho">
		<input type="hidden" name="intCommentHaisoPatternCD"     id="intCommentHaisoPatternCD">
		<input type="hidden" name="strCommentHaisoPatternMeisho" id="strCommentHaisoPatternMeisho">
		<input type="hidden" name="strCommentCreateDateTime"     id="strCommentCreateDateTime"     value="<% = apstrReqWorkCreateDateTime_THF100 %>">
		<input type="hidden" name="strCommentHatchuSoteibi"      id="strCommentHatchuSoteibi"      value="<% = apstrReqHatchuSoteibi %>">
		<input type="hidden" name="strCommentHachubi"            id="strCommentHachubi"            value="<% = apstrHachubi %>">
		<input type="hidden" name="hidCommentBaseDay"            id="hidCommentBaseDay"            value="<% = apstrBaseDay %>">
	</form>	
</div>

<input type="hidden" id="hidBackInfo_Meisai" value="<% cwStr(apPageMoveUtil.GetStringPageInfo()) %>">


<%

'--------------------------------------------------
' 画面説明HTML
'--------------------------------------------------
	Call asCreateHtml_Report()

End Sub


Function afSetNouhin(vData,vSpan,vIdx,vComment)
'************************************************************************
'*  関数名　　: Function afSetNouhin() 
'*  版数　　　: 001
'*  機能概要　: html用の納品日を返す
'*  引数　　　: vData:納品ﾃﾞｰﾀ; vSpan:何日目か(0～7); vIdx:ｲﾝﾃﾞｯｸｽ; vComment:発注ｺﾒﾝﾄ
'*  戻り値　　: html用の納品日
'*  備考　　　:
'*  更新履歴　: Rev 13.12.4 新規作成 by tamura
'************************************************************************
Dim xClass		'ｸﾗｽ名
Dim xFontClass
Dim xNouhinDate	        '納品日
Dim xOnClick	        'onclick時処理
Dim xText		        '戻り値Text
Dim xTempData           '納品日ﾃﾞｰﾀ（即受け時の判断用）
Dim xTempData_Normal    '通常設定の納品日ﾃﾞｰﾀ（即受け時の判断用）
Dim xHaisoPatternName   '配送ﾊﾟﾀｰﾝ名称
Dim xCommentDisp
Dim xHaisoBumonFlg
Dim xMeisaiTrClass
Dim xDispShiiresakiCd
Dim xWidth

	'仕入先、配送部門判断
   	if cstr(aparrMeisaiData(CON_SHIIRESAKICD,vIdx)) <> "999999999" then
		xHaisoBumonFlg    = 1
		xMeisaiTrClass    = "cell_field"
		xDispShiiresakiCd = aparrMeisaiData(CON_SHIIRESAKICD,vIdx)
	else
		xHaisoBumonFlg = 2
		xMeisaiTrClass = "cell_field_haisobumon"
		xDispShiiresakiCd = aparrMeisaiData(CON_HAISOBUMONCD,vIdx)
	end if
	
	xTempData = vData
	xHaisoPatternName = aparrMeisaiData(CON_HAISOPATTERNMEI,vIdx)
	If xTempData = "So" Then
	    '通常配送設定のデータ取得
	    Select Case vSpan
	    Case 0
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_0,vIdx)
	    Case 1
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_1,vIdx)
	    Case 2
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_2,vIdx)
	    Case 3
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_3,vIdx)
	    Case 4
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_4,vIdx)
	    Case 5
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_5,vIdx)
	    Case 6
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_6,vIdx)
	    Case 7
	        xTempData_Normal = aparrMeisaiData(CON_NOHINBI_NORMAL_7,vIdx)
	    End Select
	    If xTempData_Normal = "x" Then
	        '通常配送設定が締済なら即受け可
	        xHaisoPatternName = aparrMeisaiData(CON_HAISOPATTERNMEI_NORMAL,vIdx) & " 即受追加"
	    Else
	        xTempData = "Sx"
	    End If
	End If

	xNouhinDate = Format(Dateadd("d",vSpan,apstrBaseDay),"yyyy/mm/dd")
	xOnClick = Chr(34) & "asClickCircle('" & xNouhinDate & "','" & xHaisoBumonFlg & "','"&  aparrMeisaiData(CON_TUIKAHAISOKUBUN,vIdx) & "'," & xDispShiiresakiCd & ",'" & aparrMeisaiData(CON_SHIIRESAKIMEI,vIdx) & "'," & aparrMeisaiData(CON_HAISOPATTERNCD,vIdx) & ",'" & xHaisoPatternName & "');" & Chr(34)
	
	'発注コメント入力有無
	if vComment <> "" then
		xCommentDisp = "|有"
	else
		xCommentDisp = ""
	end if
	
	xWidth = ""
	Select Case cfGetDeviceTypeWithoutOS()
		Case G_CON_DEVICE_PC , G_CON_DEVICE_TABLET
			xWidth = " style='width:40px;'"
        Case Else    'G_CON_DEVICE_SMARTPHONE
			xWidth = " style='width:25%;'"
	End Select
	
	Select Case xTempData
		Case "To"	'指定発注日に発注すべき納品日
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = " Maru Line"
			end if
			xClass = "cell_field_hachusoteinohin"
			xText = "<td class='" & xClass & " cell_center' " & xWidth & " onclick=" & xOnClick & ">"
			xText = xText & "<span class='CircleLink" & xFontClass & "'>○</span>" & xCommentDisp & "</td>"

		Case "RTo"	'指定発注日に発注すべき特殊納品日
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = " Maru Line"
			end if
			xClass = "cell_field_hachusoteinohin"
			xText = "<td class='" & xClass & " cell_center' " & xWidth & " onclick=" & xOnClick & ">"
			xText = xText & "<span class='CircleLink" & xFontClass & " Temporary'>○</span>" & xCommentDisp & "</td>"

		Case "o"	'通常納品日
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = " Maru Line"
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & " onclick=" & xOnClick & ">"
			xText = xText & "<span class='CircleLink" & xFontClass & "'>○</span>" & xCommentDisp & "</td>"

		Case "Ro"	'特殊納品日
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = " Maru Line"
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & " onclick=" & xOnClick & ">"
			xText = xText & "<span class='CircleLink" & xFontClass & " Temporary'>○</span>" & xCommentDisp & "</td>"

		Case "x"	'納品日(過締時間)
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = "Maru"
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & ">"
			xText = xText & "<span class='" & xFontClass & "'>×</span>" & xCommentDisp & "</td>"

		Case "Rx"	'特殊納品日取り消し
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = "Maru"
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & ">"
			xText = xText & "<span class='" & xFontClass & " Temporary'>×</span>" & xCommentDisp & "</td>"

		Case "h"	'特殊休日
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = ""
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & ">"
			xText = xText & "<span class='" & xFontClass & " Temporary'>休</span>" & xCommentDisp & "</td>"
        
        Case "So"   '即受け設定納品日
            if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = " Maru Line"
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & " onclick=" & xOnClick & ">"
			xText = xText & "<span class='CircleLink" & xFontClass & "'>☆</span>" & xCommentDisp & "</td>"
        
        Case "Sx"   '即受け設定納品日（設定時間外）
            if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = "Maru"
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & ">"
			xText = xText & "<span class='" & xFontClass & "'>-</span>" & xCommentDisp & "</td>"

		Case Else	'その他
			if not cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
				xFontClass = "Maru"
			else
				xClass = xMeisaiTrClass
			end if
			xText = "<td class='" & xClass & " cell_center' " & xWidth & ">"
			xText = xText & "<span>&nbsp;</span>" & xCommentDisp & "</td>"
	End Select
	


	afSetNouhin = xText

End Function


Function afSetDateHtml(vDate,vSpan)
'************************************************************************
'*  関数名      : Function afSetDateDayname() 
'*  機能概要    : html用の日付と曜日を返す
'*  引数        : vDate:基点日
'*              : vSpan:何日目か
'*  戻り値      : html用の日付と曜日
'*  備考        :
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'************************************************************************
Dim xDate
Dim xDayName

	xDate = Format(Dateadd("d",vSpan,vDate),"yyyy/mm/dd")
	xDayName = WeekDayName(WeekDay(xDate),true)
	xDate = CLng(Mid(xDate,6,2)) & "/" & CLng(Right(xDate,2))

	afSetDateHtml = xDate & "<br>" & "(" & xDayName & ")"

End Function


Function afSetShiiresakiHaisoSettei(vIdx,rHaisoBumonFlg,rTrClass,rDispShiiresakiHaisoBumonCd)
'************************************************************************
'*  関数名　　: Function afSetShiiresakiHaisoSettei() 
'*  版数　　　: 001
'*  機能概要　: html用の日付と曜日を返す
'*  引数　　　: vDate:基点日 vSpan:何日目か
'*  戻り値　　: html用の日付と曜日
'*  備考　　　:
'*  更新履歴　: Rev 13.12.4 新規作成 by tamura
'************************************************************************

	if cstr(aparrMeisaiData(CON_SHIIRESAKICD,vIdx)) <> "999999999" then
		rHaisoBumonFlg    = 1
		if cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
			rTrClass    = "cell_field"
		else
			rTrClass    = "Select"		
		end if
		rDispShiiresakiHaisoBumonCd = aparrMeisaiData(CON_SHIIRESAKICD,vIdx)
	else
		rHaisoBumonFlg = 2
		if cfGetDeviceTypeWithoutOS = G_CON_DEVICE_PC then
			rTrClass    = "cell_field_haisobumon"
		else
			rTrClass    = "Carry"
		end if
		rDispShiiresakiHaisoBumonCd = aparrMeisaiData(CON_HAISOBUMONCD,vIdx)
	end if
	
	afSetShiiresakiHaisoSettei = true

End Function
%>

<%
Function afSetSentakuHTML(Byval vSentakuKubun, Byval vTdClass)
'************************************************************************
'*  関数名　　: Function afSetSentakuSyosai() 
'*  版数　　　: 001
'*  機能概要　: 選択の
'*  引数　　　: vDate:基点日 vSpan:何日目か
'*  戻り値　　: html用の日付と曜日
'*  備考　　　:
'*  更新履歴　: Rev 13.12.4 新規作成 by tamura
'************************************************************************
Dim xDisp
Dim xClass
Dim xHtml
Dim xRowspan
Dim xWidth
Dim xTdClass

	select case cstr(vSentakuKubun)
	case "0"
		xDisp=""
		xClass="clschkSentaku clschkSentakuEnabled"
	case "1"
		xDisp="checked"
		xClass="clschkSentaku clschkSentakuEnabled"
	case else
		xDisp="disabled"
		xClass="clschkSentaku clschkSentakuDisabled"
	end select
	
	
	select case cfGetDeviceTypeWithoutOS
		Case G_CON_DEVICE_PC
			xRowspan = ""
			xWidth   = ""
			xTdClass = vTdClass
		Case G_CON_DEVICE_TABLET
			xRowspan = ""
			xWidth   = ""
			xTdClass = ""
		Case G_CON_DEVICE_SMARTPHONE
			xRowspan = "rowspan='2'"
			xWidth   = "width='15%'"
			xTdClass = ""
	End Select
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xRowspan = "rowspan='2'"
		xWidth   = "width='15%'"
	else
		xRowspan = ""
		xWidth   = ""
	end if
	xHtml = "<td class='" & xTdClass & " cell_center' " & xRowspan & " " & xWidth & ">"
	xHtml = xHtml + "<span class='CheckBoxFrameTab'>"
	xHtml = xHtml + "<input type='checkbox' name='intSentakuKubunCsv' class='" & xClass & "'" & xDisp & ">"
	xHtml = xHtml + "</span>"
	xHtml = xHtml + "</td>"
	afSetSentakuHTML = xHtml
End Function


Sub asCreateHtml_Report()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Report()
'*  機能概要    : 画面説明のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 コードチェックツール反映 by 吉村
'************************************************************************

Dim xDivReportWidth
Dim xDivReportCol1
Dim xDivReportCol2
Dim xReportTdClass
Dim xReportFontClass
select case cfGetDeviceTypeWithoutOS
case G_CON_DEVICE_PC
	xDivReportWidth        = "460px"
	xDivReportCol1         = "105px"
	xDivReportCol2         = "350px"
	xReportFontClass       = ""
case G_CON_DEVICE_TABLET
	xDivReportWidth        = "470px"
	xDivReportCol1         = "105px"
	xDivReportCol2         = "360px"
	xReportFontClass       = "Maru"
case G_CON_DEVICE_SMARTPHONE
	xDivReportWidth        = "100%"
	xDivReportCol1         = "60px"
	xDivReportCol2         = "*"
	xReportFontClass       = "Maru"
end select
%>
<div id="idBackReportLayer" style="display:none;">
	<div id="idBackMeisaiReportLayer" style="height:auto; width:<%=xDivReportWidth%>;">
		<%select case cfGetDeviceTypeWithoutOS%> 
		<%case G_CON_DEVICE_PC%>	
		<%case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
		    <table width="100%" border="0" cellspacing="0" cellpadding="0">
		    <tr>
		        <td align="left">
		            <table>
		            <tr>
		                <td>
							<input type="button" value="閉じる" class="inputCloseButton" style="width:100px;height:40px;" onclick="cfClosePopup();">
		                </td>
					</tr>
		            </table>
		        </td>
		    </tr>
		    <tr>
		        <td>
		        	&nbsp;
		        </td>
		    </tr>
		    </table>
		<%end select%>
	    
		<table class="tbl_radius tbl_shadow tbl_border">
	        <tr>
	            <td>
		            <table width="<%=xDivReportWidth%>" class="tbl_radius tbl_shadow">
			            <tr>
				            <td class="cell_header cell_center" width="105px">
				            	項目
				            </td>
				            <td class="cell_header cell_center" width="350px">
		                        内容
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field cell_center">
					            <span class='<%=xReportFontClass%>'>○</span>
				            </td>
				            <td class="cell_field cell_left">
		                        配送カレンダで設定された納品可能日(配送日)
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field cell_center">
					             <span class='<%=xReportFontClass%>'>×</span>
				            </td>
				            <td class="cell_field cell_left">
		                        納品可能日(配送日)だが締時間(締日)を過ぎた日
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field cell_center">
					            &nbsp;
				            </td>
				            <td class="cell_field cell_left" style="padding:3px;">
		                        配送カレンダに設定されていない日(未配送日)
		                        <%If apblnShowTuikaHaisouDesc Then %>
		                        、<br>もしくは即受け追加配送で臨時設定がある日
		                        <%End If %>
				            </td>
			            </tr>
			            <tr class="clsReportNyuryokut">
				            <td class="cell_field cell_center">
					            有
				            </td>
				            <td class="cell_field cell_left">
		                        発注コメントが登録されている納品日
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field cell_center">
					            <span class='<%=xReportFontClass%> Temporary'>○</span>
				            </td>
				            <td class="cell_field cell_left">
		                        臨時カレンダで設定されたイレギュラー納品可能日(配送日)
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field cell_center">
					            <span class='<%=xReportFontClass%> Temporary'>×</span>
				            </td>
				            <td class="cell_field cell_left">
		                        臨時カレンダ設定されたイレギュラー未配送日
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field cell_center">
					            <span class="Temporary">休</span>
				            </td>
				            <td class="cell_field cell_left" style="padding:3px;">
		                        臨時カレンダ設定されたイレギュラー未配送日 <br>
		                        または、配送カレンダで休日設定された日
				            </td>
			            </tr>
			            <%If apblnShowTuikaHaisouDesc Then %>
			            <tr>
				            <td class="cell_field cell_center">
					            <span class='<%=xReportFontClass%>' >☆</span>
				            </td>
				            <td class="cell_field cell_left">
		                        即受け追加配送設定された納品可能日
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field cell_center">
					            <span class='<%=xReportFontClass%>' >-</span>
				            </td>
				            <td class="cell_field cell_left">
		                        即受け追加配送範囲外の日
				            </td>
			            </tr>
			            <%End If %>
			            <tr>
				            <td class="cell_field cell_center">
					            <input type="checkbox" id="reportCheckBox"/>
				            </td>
				            <td class="cell_field cell_left" style="padding:3px;">
		                        チェックをいれて入力ボタンを押下すると複数の仕入先を切り替えながら発注入力ができます<br>
		                        <span style="vertical-align:middle;">※ただし、背景が<span class="cell_field_hachusoteinohin cell_center" style="width:40px;height:20px;">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span>の納品日のみ</span>
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field_hachusoteinohin cell_center">
					            <span class='<%=xReportFontClass%>'>○</span>
				            </td>
				            <td class="cell_field cell_left">
		                        指定した発注日に設定されている納品日(配送日)
				            </td>
			            </tr>
			            <tr>
				            <td class="cell_field_haisobumon cell_center">
					            (配送)＊＊
				            </td>
				            <td class="cell_field cell_left">
		                        自社配送ｾﾝﾀｰ情報
				            </td>
			            </tr>
			            <tr class="clsReportNyuryokut">
				            <td class="cell_field cell_center">
								<%select case cfGetDeviceTypeWithoutOS%>
								<%case G_CON_DEVICE_PC%>
					            	<img src="<% = G_CON_IMG_BTN_NYURYOKU_ORANGE %>" id="imgReportNyuryoku" name="imgReportNyuryoku" class="img_button" alt="発注コメント入力" />
								<%case G_CON_DEVICE_TABLET%>
								    <table width="100%" class="tblCommentBtn">
								    <tr>
								        <td align="center" valign="middle">入力</td>
								    </tr>
								    </table>
								<%case G_CON_DEVICE_SMARTPHONE%>
									<table width="100%" class="tblSearchBtn command_radius">
									<tr>
									    <td align="center" valign="middle" class="inputHacchuComment">発注コメント入力</td>
									</tr>
									</table>
								<%end select%>
				            </td>
				            <td class="cell_field cell_left">
		                        クリックをすると発注コメント入力画面が表示されます
				            </td>
			            </tr>
				    </table>
			    </td>
			</tr>
		</table>
	</div>
</div>
<%
End Sub
%>

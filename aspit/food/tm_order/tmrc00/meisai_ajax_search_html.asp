<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->


Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************

	'--------------------------------------------------
	' 検索条件表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Jyoken()

	'--------------------------------------------------
	' 明細一覧表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Main()



End Sub

Sub asCreateHtml_Meisai_Search_Jyoken()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Jyoken()
'*  機能概要    : 検索条件表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
	Dim xstrArrTenpo
	Dim xstrOtherTenpo

    Dim xIdx
    	
    Dim xstrDispPattern
    Dim xstrHyojiTani

    Dim xSort
    Dim xSelectIdx
    Dim xVal
    Dim xDispPDFTbl  'PDF出力ﾎﾞﾀﾝﾃｰﾌﾞﾙ表示切替
    Dim xDispPDFAll  'PDF(全店舗)ﾎﾞﾀﾝ表示切替
    Dim xDispPDF     'PDF(選択店舗)ﾎﾞﾀﾝ表示切替
    Dim xDispPDFTenpo'PDF(店舗ログイン用)ﾎﾞﾀﾝ表示切替

    Dim apblnBackBtn
    Dim apblnNextBtn
    Dim apblnBtnTable
    Dim xintSelectCnt
    
    Dim xstrDescription

    Select Case CInt(xintPattern)
    Case P_CON_KENSAKU_HAISO
        xstrDispPattern = "配送情報"
        xstrDescription = "配送変更"
    Case P_CON_KENSAKU_SHIME
        xstrDispPattern = "締情報"
        xstrDescription = "締時間変更"
    Case Else
        xstrDispPattern = "配送・締情報"
        xstrDescription = "配送・締時間変更"
    End Select


    '次へ/前へボタン表示制御
    '初期化
    apblnBackBtn = "hidden"
    apblnNextBtn = "hidden"
    apblnBtnTable = "display:none;"	

    If (apstrWkComType <> CON_SIIRE) and (apstrWkComType <> CON_TENPO) Then
        '仕入先・店舗ログイン以外
        If xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then
            '店舗単位
            xintSelectCnt = apintTenpoCnt
            For xIdx = 0 to apintTenpoCnt
			    xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
			    If CStr(xVal) = CStr(apstrSelectTenpoCd) Then 
				    xSelectIdx = xIdx
			    End If
            Next
            
		    '現在の選択位置が0よりも大きい場合は、「前へ」を表示
		    If 0 < xSelectIdx Then
			    apblnBackBtn = "visible"
		    End If 
    	
		    '現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
		    If xSelectIdx < apintTenpoCnt Then
			    apblnNextBtn = "visible"
		    End If

	        'いずれかのボタンが表示されている場合はボタン領域を表示
	        If apblnBackBtn = "visible" or apblnNextBtn = "visible" Then
		        apblnBtnTable = "display:block;"
	        End If
        Else
            '仕入先単位
            xintSelectCnt = apintShiireCnt
            For xIdx = 0 to apintShiireCnt
		        xVal = Right("00000000" & apstrSelShiireData(0,xIdx), 8) & apstrSelShiireData(2, xIdx)
		        If CStr(xVal) = CStr(apstrSelectShiireCd) Then 
			        xSelectIdx = xIdx
		        End If
            Next
            
	        '現在の選択位置が0よりも大きい場合は、「前へ」を表示
	        If 0 < xSelectIdx Then
		        apblnBackBtn = "visible"
	        End If 
    	
	        '現在の選択位置が総選択肢件数よりも小さい場合は、「次へ」を表示
	        If xSelectIdx < apintShiireCnt Then
		        apblnNextBtn = "visible"
	        End If

            'いずれかのボタンが表示されている場合はボタン領域を表示
            If apblnBackBtn = "visible" or apblnNextBtn = "visible" Then
	            apblnBtnTable = "display:block;"
            End If
        End If
    End If

	'PDF出力ﾎﾞﾀﾝ表示制御
	xDispPDFTbl = "display:none;"
	xDispPDFAll = "display:none;"
	xDispPDF = "display:none;"
	xDispPDFTenpo = "display:none;"

	If (apstrWkComType = CON_SIIRE) or (apstrWkComType = CON_TENPO) Then
    	'仕入先、店舗ﾛｸﾞｲﾝ時はデータ出力ボタンのみ
		xDispPDFTenpo = "display:block;"
		xDispPDFAll = "display:none;"
		xDispPDF = "display:none;"
	Else
        If xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then
            '対象が2店舗以上の場合、「全データ出力」ﾎﾞﾀﾝを表示
	        If apintTenpoCnt > 0 Then
		        xDispPDFAll = "display:block;"
	        End If
	        
	        If (apintTenpoCnt >= 0) Then
		        xDispPDF = "display:block;"
	        End If
        Else
            '対象仕入先が2つ以上の場合、「全データ出力」ﾎﾞﾀﾝを表示
	        If apintShiireCnt > 0 Then
		        xDispPDFAll = "display:block;"
	        End If
	        
	        If (apintShiireCnt >= 0) Then
		        xDispPDF = "display:block;"
	        End If
        End If	
	End If

    'いずれかのボタンが表示されている場合はボタン領域を表示
	If xDispPDFAll = "display:block;" or xDispPDF = "display:block;" or xDispPDFTenpo = "display:block;" Then
		xDispPDFTbl = "display:block;"
	End If
	
	%>

<form name="frmMeisai">
<!-- 検索条件部作成 -->

<!-- ページ遷移用hidden -->
<input type="hidden" id="hidSelPos" value="<%=xSelectIdx%>">
	
<!-- 前へ / 次へ ボタン -->	
    
    <br />
	<table style="<%=apblnBtnTable%>">
		<tr>
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button img_left" id="btnPrevData" alt="前のデータ"
				     onclick="asjBtnMovePage('0', <%=xintHyojiTani %>);" style="visibility:<%=apblnBackBtn%>" />
			</td>  
			<td>
				<img src="<%=G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button img_right" id="btnNextData" alt="次のデータ"
				     onclick="asjBtnMovePage('1', <%=xintHyojiTani %>);" style="visibility:<%=apblnNextBtn%>" />
			</td>
		</tr>
	</table>

    <div id="divInfo" class="divKensakuFrame" style="height:auto; width:850px; padding:10px;">
	<table>
	<colgroup>
	    <col width="100px">
	    <col width="300px">
	    <col width="65px">
	    <col width="5px">
	    <col width="*">
	</colgroup>
    <%If apstrWkComType = CON_SIIRE Then '仕入先ログイン%>
    <%  xstrArrTenpo = Split(xstrTenpoNm, ",")
	    xstrOtherTenpo = ""
	    If UBound(xstrArrTenpo) > 0 and Trim(xstrArrTenpo(0)) <> "選択無し"Then
	        '店舗が複数選択 and 選択無しを含まない
    	    xstrOtherTenpo = "　その他" & UBound(xstrArrTenpo) & "店舗"
        End If
    %>
    	<tr>
		    <td>表示パターン</td>
		    <td>：&nbsp;&nbsp;<%=xstrDispPattern %></td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>	
		</tr>
		<tr>
			<td>対象期間</td>
			<td>：&nbsp;&nbsp;<%=apstrSelTaishoKikan %></td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>	
		</tr>
		<tr>
			<td>企業名</td>
			<td>：&nbsp;&nbsp;<%=xstrKigyoNm %></td>
			<td>店舗名</td>
			<td>：</td>
			<td><%=xstrArrTenpo(0) %><%=xstrOtherTenpo %></td>	
		</tr>
    <%ElseIf apstrWkComType = CON_TENPO Then '店舗ログイン%>
		<tr>
		    <td>表示パターン</td>
		    <td>：&nbsp;&nbsp;<%=xstrDispPattern %></td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>	
		</tr>
		<tr>
			<td>対象期間</td>
			<td>：&nbsp;&nbsp;<%=apstrSelTaishoKikan %></td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>	
		</tr>
		<tr>
			<td>仕入先名</td>
			<td>：&nbsp;&nbsp;<%=xstrShiireNm %></td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>
		    <td>&nbsp;</td>	
		</tr>
    <%Else %>
		<tr>
		    <td>表示パターン</td>
		    <td>：&nbsp;&nbsp;<%=xstrDispPattern %></td>
    		<%  'FCｼﾞｰ・ｻﾞｰログイン且つ店舗単位時、企業名を表示する
    		If (CInt(apintFcMode) = G_CON_FC_MODE_SEE or CInt(apintFcMode) = G_CON_FC_MODE_SER) and xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then %>
			    <td>企業名</td>
			    <td>：</td>
			    <td><%=apstrDispKigyoNm %></td>	
            <%Else %>
			    <td>&nbsp;</td>
			    <td>&nbsp;</td>
			    <td>&nbsp;</td>	
            <%End If %>
		</tr>
		<tr>
			<td>対象期間</td>
			<td>：&nbsp;&nbsp;<%=apstrSelTaishoKikan %></td>
			<td>店舗名</td>
			<td>：</td>
			<%If xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then %>
    			<td>
    			<%  If apintTenpoCnt > 0 Then %>
			            <select id="idSelTenpo" name="selTenpo" style="width:290px;height:22px;" onchange="asjSelMeisaiTenpoChange(this.value)">
					    <%	for xIdx = 0 to apintTenpoCnt
					   	        xVal = Right("00000000" & apstrSelTenpoData(2,xIdx), 8) & Right("0000" & apstrSelTenpoData(0,xIdx), 4)
					   	        if cstr(xVal) = cstr(apstrSelectTenpoCd) then  %>
						   		    <option value="<%=xVal%>" selected>
						   			    <%=apstrSelTenpoData(1, xIdx)%>
						   		    </option>
						    <%	else %>
								    <option value="<%=xVal%>">
									    <%=apstrSelTenpoData(1, xIdx)%>
								    </option>
						     <% end if %>
			           <%   next %>
			            </select>
                <%  Else %>
                        <%=apstrSelTenpoData(1, 0)%>
                <%  End If %>
    			</td>
    			<%xstrHyojiTani = "店舗単位" %>
    		<%Else %>
    			<td><%=xstrTenpoNm %></td>
    			<%xstrHyojiTani = "仕入先単位" %>
    		<%End If %>
		</tr>
		<tr>
			<td>表示単位</td>
			<td>：&nbsp;&nbsp;<%=xstrHyojiTani %></td>
			<td>仕入先名</td>
			<td>：</td>
			<%If xintHyojiTani = P_CON_KENSAKU_TENPO_TANI Then %>
    			<td><%=xstrShiireNm %></td>	
    		<%Else %>
    			<td>
    			<%  If apintShiireCnt > 0 Then %>
			            <select id="idSelShiire" name="selShiire" style="width:290px;height:22px;" onchange="asjSelMeisaiShiireChange(this.value)">
					    <%	for xIdx = 0 to apintShiireCnt
					   	        xVal = Right("00000000" & apstrSelShiireData(0, xIdx), 8) & apstrSelShiireData(2, xIdx)
					   	        if cstr(xVal) = cstr(apstrSelectShiireCd) then  %>
						   		    <option value="<%=xVal%>" selected>
						   			    <%=apstrSelShiireData(1, xIdx)%>
						   		    </option>
						    <%	else %>
								    <option value="<%=xVal%>">
									    <%=apstrSelShiireData(1, xIdx)%>
								    </option>
						     <% end if %>
			           <%   next %>
			            </select>
                <%  Else %>
                        <%=apstrSelShiireData(1, 0)%>
                <%  End If %>
    			</td>
    		<%End If %>
		</tr>
    <%End If %>
    </table>


		<%
		'ページ遷移用hidden項目 
		%>
		<input type="hidden" id="hidTenpo"		    value="<%= xstrTenpoIdx %>">    <!--店舗INDEX(ページ遷移用) -->
		<input type="hidden" id="hidTenpoNm"		value="<%= xstrTenpoNm %>">
    	<input type="hidden" id="hidKitenDay"       value="<%= apstrKitenDay %>">

	    <!-- 引継用隠し項目 -->
	    <input type="hidden" id="hidWkCreateDate"   value="<%=apstrSysDate%>">
	    <input type="hidden" id="hidselHyoujiTani"  value="<%=xintHyojiTani%>">
	    <input type="hidden" id="hidselTenpo"       value="<%=xstrTenpoIdx%>">
	    <input type="hidden" id="hidselTenpoNm"     value="<%=xstrTenpoNm%>">
	    <input type="hidden" id="hidselShiire"      value="<%=xlngShiireCD%>">
	    <input type="hidden" id="hidselShiireNm"    value="<%=xstrShiireNm%>">
	    <input type="hidden" id="hidselKigyo"       value="<%=xlngKigyoCD%>">
	    <input type="hidden" id="hidselKigyoNm"     value="<%=xstrKigyoNm%>">
    	
	    <input type="hidden" id="hidselMeisaiTenpo">
	    <input type="hidden" id="hidselMeisaiShiire">
		
    </div>

	<!-- PDF出力ﾎﾞﾀﾝ表示 -->
	<br>
	<table style="<%=xDispPDFTbl%>">
		<tr>
			<!-- 全データ出力 -->
			<td style="<%=xDispPDFAll%>">
				<img src="<%=G_CON_IMG_BTN_ALLDATA_PDF%>" class="img_button" id="btnOutPDFAll" alt="全店舗PDF出力"
				onclick="asjOutPDFAllOnClick();" />&nbsp;&nbsp;&nbsp;
			</td>
			<!-- 選択データ出力 -->
			<td style="<%=xDispPDF%>">
			    <%If xintSelectCnt > 0 Then%>
				    <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="btnOutPDF" alt="選択店舗PDF出力"
				    onclick="asjOutPDFOnClick(<%=xintHyojiTani%>);" />
                <%Else%>
				    <img src="<%=G_CON_IMG_BTN_SELECTDATA_PDF%>" class="img_button" id="Img1" alt="選択店舗PDF出力"
				    onclick="asjOutPDFAllOnClick();" />
                <%End If %>
			</td>
			<!-- データ出力 -->
			<td style="<%=xDispPDFTenpo%>">
				<img src="<%=G_CON_IMG_BTN_DATA_PDF%>" class="img_button" id="btnOutPDFTenpo" alt="店舗PDF出力"
				onclick="asjOutPDFAllOnClick();" />
			</td>	      
		</tr>
	</table>
	<br>

    <table>
	    <colgroup>
		    <col width="25px">
		    <col width="130px">
		    <col width="25px">
		    <col width="100px">
		    <col width="25px">
		    <col width="200px">
	    </colgroup>
        <tr>
            <td class="cell_BGColor_Modify" style="border:solid 1 black;">&nbsp;</td>
            <td>&nbsp;：<%=xstrDescription %></td>
            <%If xintPattern <> P_CON_KENSAKU_SHIME Then %>
                <td class="cell_BGColor_HoiiDay cell_center" style="border:solid 1 black;">休</td>
                <td>&nbsp;：配送休み</td>
                <td class="cell_BGColor_AffectedPrevShime cell_center" style="border:solid 1 black;">&nbsp;</td>
                <td>&nbsp;：<span class="forLinkText" id="linkShimeSetsumei">通常とは異なる締め処理</span></td>
            <%End If %>
        </tr>
    </table>
	<br>
</form>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 14.05.22  追加締時間の表示追加 by 原田
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'*              : Rev 19.4.2   No.19_005 配送確認カレンダの祝日表示改修(s-928) by 末永
'************************************************************************
	Dim xIdx
	Dim xIdxDay
	Dim xNohinMonth(30)
	Dim xBorderR(30)
	Dim xBGColor(30)
	Dim xBGColorMon(30)
	Dim xBGColorDay(30)
	Dim xFontColorMon(30)
	Dim xFontColorDay(30)
	Dim xStartMonth
	Dim xColCnt
	Dim xPrevKeyCD
	Dim xstrDispInfo
	Dim xstrHeaderDay
	
	Dim xVal
	
	Dim xIdxTmp
    Dim xRowSpan
	Dim xColSpan
	Dim xYobiCnt
	Dim xVisibleBtn         'ボタン表示スタイル
	Dim xTopFlg
    
    xPrevKeyCD = ""

    Select Case CInt(xintPattern)
    Case P_CON_KENSAKU_HAISO
        xstrDispInfo = "発注日"
        xstrHeaderDay = "納品日"
    Case P_CON_KENSAKU_SHIME
        xstrDispInfo = "締時間"
        xstrHeaderDay = "受注日"
    Case Else
        xstrDispInfo = "発注日・締時間"
        xstrHeaderDay = "納品日"
    End Select
    
    
%>
	<div id="idDisplayMeisai" style="width:100%;">


	<table width="1240px" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
	    <col width="279px">
	    <%For xIdx = 0 to 30 %>
		    <col width="31px">
		<%Next %>
	</colgroup>
	<!-- ヘッダ -->
		<tr>
		    <td class="cell_header cell_center">
		        配送パターン名
			</td>
		    <td class="cell_header cell_center" colspan=31>
		        <%=xstrDispInfo %>
			</td>
		</tr>
		<tr>
		    <td class="cell_header cell_center" rowspan=3>
		        <%=xstrHeaderDay %>
			</td>
			
			<!-- 対象期間開始月を退避 -->
			<%xStartMonth = DatePart("m", xstrStartDate)
			  xColCnt = 0%>
    	    <%For xIdx = 0 to 30
    	        If xStartMonth = DatePart("m", DateAdd("d", xIdx, xstrStartDate)) Then
    	            '対象期間開始月と納品月が同じ間セル結合
    	            xColCnt = xColCnt + 1
    	        Else%>
		            <td class="cell_field_Calender cell_field_Padding_On" colspan=<%=xColCnt %>>
		                <%=xStartMonth %>月
			        </td>
			        <%Exit For%>
			    <%End If %>
    		<%Next %>
    		
    		<%If xIdx =< 30 Then %>
    		    <!-- 対象期間開始月と納品月が同じじゃなくなったら次月として以降のセルを結合 -->
	            <td class="cell_field_Calender cell_field_Padding_On" colspan=<%=31 - xColCnt %>>
	                <%=CInt(DatePart("m", DateAdd("d", xIdx, xstrStartDate))) %>月
		        </td>
            <%Else %>
                <!--月をまたがない場合は31日分セル結合-->
	            <td class="cell_field_Calender cell_field_Padding_On" colspan=31>
	                <%=CInt(xStartMonth) %>月
		        </td>
    		<%End If %>
		</tr>
		<!-- 納品日 -->
		<tr>
    	    <%For xIdx = 0 to 30
    	        If WeekDay(DateAdd("d", xIdx, xstrStartDate), 1) = 1 Then
                    '日曜日の場合セル左辺の罫線を太くする・背景色を変更
    	            xBorderR(xIdx) = "cell_borderL_Bold"
                    xBGColor(xIdx) = "cell_BGColor_SunDay"
                Else
    	            xBorderR(xIdx) = ""
    	            If (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_1, 0))) or _
    	               (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_2, 0))) or _
    	               (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_3, 0))) or _
    	               (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_4, 0))) or _
                       (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_5, 0))) or _
                       (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_6, 0))) or _
                       (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_7, 0))) or _
                       (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_8, 0))) or _
                       (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_9, 0))) or _
    	               (CStr(DateAdd("d", xIdx, xstrStartDate)) = Cstr(xSVM2014List(P_CON_COL_SVM_HOLIDAY_10, 0))) Then
    	                '祝祭日の場合、背景色を変更
    	                xBGColor(xIdx) = "cell_BGColor_SunDay"
    	            Else
    	                If WeekDay(DateAdd("d", xIdx, xstrStartDate), 1) = 7 Then
    	                    '土曜日の場合、背景色を変更
    	                    xBGColor(xIdx) = "cell_BGColor_SaturDay"
    	                Else
    	                    xBGColor(xIdx) = ""
    	                End If
    	            End If
                End If
    	    %>
    	    
		        <td class="cell_field_Calender cell_center <%=xBGColor(xIdx) %> cell_field_Padding_On <%=xBorderR(xIdx) %>">
		            <%=CInt(DatePart("d", DateAdd("d", xIdx, xstrStartDate))) %>
		            <!-- 納品月を格納(配送情報時の表示月の表示有無用) -->
		            <%xNohinMonth(xIdx) = CInt(DatePart("m", DateAdd("d", xIdx, xstrStartDate))) %>
			    </td>
    		<%Next %>
		</tr>
		<!-- 納品曜日 -->
		<tr>
    	    <%For xIdx = 0 to 30 %>
		        <td class="cell_field_Calender cell_center <%=xBGColor(xIdx) %> cell_field_Padding_On <%=xBorderR(xIdx) %>">
		            <%=afSelected_YobiGet(DateAdd("d", xIdx, xstrStartDate)) %>
			    </td>
    		<%Next %>
		</tr>
	<!-- 明細 -->
		<%For xIdx = 0 To UBound(xSVM2014List, 2) %>
            <%If xintHyojiTani = P_CON_KENSAKU_SHIIRESAKI_TANI Then %>
                <%If xPrevKeyCD <> Right("00000000" & xSVM2014List(P_CON_COL_SVM_KIGYO_CD, xIdx), 8) & Right("0000" & xSVM2014List(P_CON_COL_SVM_TENPO_CD, xIdx), 4) Then
                    '1レコード目または、前レコードと企業CD+店舗CDが一致しない場合ヘッダ表示%>
		            <tr>
		                <td class="cell_field_orange cell_field" colspan=32>
	                        <!-- 店舗CD・店舗名称表示 -->
	                        <%=xSVM2014List(P_CON_COL_SVM_TENPO_CD, xIdx) %>：<%=xSVM2014List(P_CON_COL_SVM_TENPO_NM, xIdx) %>
			            </td>
		            </tr>
                <%End If %>
                <%xPrevKeyCD = Right("00000000" & xSVM2014List(P_CON_COL_SVM_KIGYO_CD, xIdx), 8) & Right("0000" & xSVM2014List(P_CON_COL_SVM_TENPO_CD, xIdx), 4) %>
            <%Else %>
                <%If xPrevKeyCD <> Right("00000000" & xSVM2014List(P_CON_COL_SVM_KIGYO_CD, xIdx), 8) & Right("000000000" & xSVM2014List(P_CON_COL_SVM_SHIIRE_CD, xIdx), 9) Then
                    '1レコード目または、前レコードと企業CD+仕入先CDが一致しない場合ヘッダ表示%>
		            <tr>
		                <td class="cell_field_orange cell_field" colspan=32>
		                    <!-- 仕入先CD・仕入先名称表示 -->
                            <%=xSVM2014List(P_CON_COL_SVM_SHIIRE_CD, xIdx) %>：<%=xSVM2014List(P_CON_COL_SVM_SHIIRE_NM, xIdx) %>
			            </td>
		            </tr>
                <%End If %>
                <%xPrevKeyCD = Right("00000000" & xSVM2014List(P_CON_COL_SVM_KIGYO_CD, xIdx), 8) & Right("000000000" & xSVM2014List(P_CON_COL_SVM_SHIIRE_CD, xIdx), 9) %>
            <%End If %>

		    <tr>
		        <!-- 配送ﾊﾟﾀｰﾝ名 -->
		        <!--@2014/05/22--追加締時間表示対応-->
                <% If CInt(xSVM2014List(P_CON_COL_SVM_ADD_HAISO_FLG, xIdx)) = 1 Then
                    '追加配送(=1)の場合は配送ﾊﾟﾀｰﾝ名"即受追加",全枠非表示%>
	                <td class="cell_field1_tmrc00 cell_field" rowspan=2>
	                　即受追加
		            </td>
		        <% Else
		            '下の枠を非表示%>
		            <td class="cell_field2_tmrc00 cell_field" rowspan=2>
	                    <%=xSVM2014List(P_CON_COL_SVM_HAISO_NM, xIdx) %>
		            </td>
		        <% End If %> 
		        <!-- 表示月 -->
    	        <%For xIdxDay = 0 to 30
    	            
    	            If CStr(xSVM2014List(P_CON_COL_SVM_DISP_DAY_1 + xIdxDay, xIdx)) = "休" Then
    	                '臨時休日設定がある場合が背景色を変更
    	                xBGColorMon(xIdxDay) = "cell_BGColor_HoiiDay"
    	                xBGColorDay(xIdxDay) = "cell_BGColor_HoiiDay"
    	            Else
    	                If CInt(xintPattern) = P_CON_KENSAKU_HAISOSHIME Then
                            '配送・締情報の場合表示月(配送臨時)と表示日(締時間臨時)の背景色を個別に設定
    	                    xBGColorMon(xIdxDay) = xBGColor(xIdxDay)
    	                    xBGColorDay(xIdxDay) = xBGColor(xIdxDay)
                           
                            Select Case  Left(xSVM2014List(P_CON_COL_SVM_HACCHUBI_1 + xIdxDay, xIdx), 1)
                                Case "2"
                                    '臨時配送設定がある場合は表示月の背景色を変更
        	                        xBGColorMon(xIdxDay) = "cell_BGColor_Modify"
                                Case "3"
        	                        '先行で締処理が行われる設定がある場合は表示月の背景色を変更
        	                        xBGColorMon(xIdxDay) = "cell_BGColor_AffectedPrevShime"
        	                End Select

    	                    If Mid(xSVM2014List(P_CON_COL_SVM_HACCHUBI_1 + xIdxDay, xIdx), 2, 1) = "2" Then
        	                    '臨時締時間設定がある場合は表示日の背景色を変更
        	                    xBGColorDay(xIdxDay) = "cell_BGColor_Modify"
    	                    End If
                        Else
                            Select Case  Left(xSVM2014List(P_CON_COL_SVM_HACCHUBI_1 + xIdxDay, xIdx), 1)
                                Case "2"
                                    '臨時設定がある場合が背景色を変更
                                    xBGColorMon(xIdxDay) = "cell_BGColor_Modify"
                                    xBGColorDay(xIdxDay) = "cell_BGColor_Modify"
                                Case "3"
                                    '先行で締処理が行われる設定がある場合は表示月の背景色を変更
                                    xBGColorMon(xIdxDay) = "cell_BGColor_AffectedPrevShime"
                                    xBGColorDay(xIdxDay) = "cell_BGColor_AffectedPrevShime"
                                Case Else
                                    xBGColorMon(xIdxDay) = xBGColor(xIdxDay)
                                    xBGColorDay(xIdxDay) = xBGColor(xIdxDay)
                            End Select
    	                End If
	                End If

                    xFontColorMon(xIdxDay) = "cell_FontBlack"
                    xFontColorDay(xIdxDay) = "cell_FontBlack"

                    '表示月の表示内容と文字色の判定
                    If CStr(xSVM2014List(P_CON_COL_SVM_DISP_MON_1 + xIdxDay, xIdx)) = "0" Then
                        '休日設定の場合、表示無し
                        xVal = "&nbsp;"
                    Else
                        If xintPattern = P_CON_KENSAKU_HAISO Then
                            '表示パターンが配送情報
                            If CInt(xSVM2014List(P_CON_COL_SVM_DISP_MON_1 + xIdxDay, xIdx)) = xNohinMonth(xIdxDay) Then
                                '納品月と発注月が同じ場合、表示無し
                                xVal = "&nbsp;"
                            Else
                                '納品月と発注月が違う場合、表示月・表示日の文字色を青にする
                                xVal = xSVM2014List(P_CON_COL_SVM_DISP_MON_1 + xIdxDay, xIdx)
                                xFontColorMon(xIdxDay) = "cell_FontBlue"
                                xFontColorDay(xIdxDay) = "cell_FontBlue"
                            End If
                        ElseIf xintPattern = P_CON_KENSAKU_HAISOSHIME Then
                            '表示パターンが配送・締情報
                            If CInt(Left(Right("0" & xSVM2014List(P_CON_COL_SVM_DISP_MON_1 + xIdxDay, xIdx), 4), 2)) <> xNohinMonth(xIdxDay) Then
                                '納品月と発注月が違う場合、表示月の文字色を青にする
                                xFontColorMon(xIdxDay) = "cell_FontBlue"
                            End If
                            xVal = CInt(Right(xSVM2014List(P_CON_COL_SVM_DISP_MON_1 + xIdxDay, xIdx), 2))
                        Else
                            '表示パターンが上記以外
                            xVal = xSVM2014List(P_CON_COL_SVM_DISP_MON_1 + xIdxDay, xIdx)
                        End If
                    End If
                %>

		            <td class="cell_field_Calender <%=xFontColorMon(xIdxDay) %> cell_hidden_bottom <%=xBGColorMon(xIdxDay) %> cell_center <%=xBorderR(xIdxDay) %> ">
                        <%=xVal %>
			        </td>
    		    <%Next %>
		    </tr>
		    <tr>
		        <!-- 表示日 -->
    	        <%For xIdxDay = 0 to 30 %>
		            <td class="cell_field_Calender <%=xFontColorDay(xIdxDay) %> cell_hidden_top <%=xBGColorDay(xIdxDay) %> cell_center <%=xBorderR(xIdxDay) %>" style="padding:0px;">
		                <%=xSVM2014List(P_CON_COL_SVM_DISP_DAY_1 + xIdxDay, xIdx) %>
			        </td>
    		    <%Next %>
		    </tr>
		<%Next %>


	</table>
	<%If xintPattern <> P_CON_KENSAKU_HAISO Then %>
	    <!--表示パターンが配送情報以外-->
    	<br />
        <span>注意）1日のサイクルは04:01～28:00（04:00）となります</span>
    <%End If %>
    </div>

<%
End Sub

Function afOpenReportHTML()
'************************************************************************
'*  関数名　　: Function afOpenReportHTML()
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値    : True:成功 False:失敗
'*  備考　　　:
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenReportHTML = False
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
    xobjSvf.pLayoutFileName = "tmrc00.xml"
    
	'データ抽出SQL
	xobjSvf.pSql = apstrSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
		    var jOption
		    jOption = ''
		    jOption = jOption + 'width = 900'
		    jOption = jOption + ',height = 600'
		    jOption = jOption + ',left = 50'
		    jOption = jOption + ',top = 50'
		    jOption = jOption + ',menubar = no'
		    jOption = jOption + ',toolbar = no'
		    jOption = jOption + ',location = no'
		    jOption = jOption + ',status = no'
		    jOption = jOption + ',resizable = yes'
		    jOption = jOption + ',scrollbars = no'
		    SubPdfWin = window.open('../tmrc00/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)
			
		//-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If

	afOpenReportHTML = True
	
	
End Function
%>

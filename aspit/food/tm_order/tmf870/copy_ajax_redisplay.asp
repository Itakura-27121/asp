<%
Response.Charset = "Shift_JIS"

''<!-- copy_ajax_redisplay.asp -->

Sub asCreateHtml_CopyTo_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_CopyTo_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する(複写登録)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************

	'--------------------------------------------------
	' 明細一覧表示部
	'--------------------------------------------------
	Call asCreateHtml_Copy_Search_Main()

End Sub

Sub asCreateHtml_Copy_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Copy_Search_Main()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	Dim xIdx
	Dim xIdxHD
	Dim xIdxTmp
	Dim xBGColor
    Dim xRowSpan
	Dim xColSpan
	Dim xYobiCnt
	Dim xTopFlg

    Dim xWkValShimeJikan(6)
    Dim xWkIdx
    
    Dim xOldKigyoCD
    Dim xOldS_EigyoshoCD

    xOldKigyoCD         = -1
    xOldS_EigyoshoCD    = -1

	Dim xKobetuSetteiFlg    '通常配送:個別設定ﾌﾗｸﾞ　追加配送:個別設定フラグ(追加配送)

    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '通常配送
        xKobetuSetteiFlg = P_CON_COL_KOBETUSETTEI_FLG
    Else
        '追加配送
        xKobetuSetteiFlg = P_CON_COL_TUIKA_KOBETU_FLG
    End If
%>
    <br />
    <table width="55%" style="margin-left:80px;">
    <colgroup>
        <col width="15%">
        <col width="85%">
    </colgroup>

    <tr>
        <td>
            <img  name="imgArrow" alt="矢印"  src="<% = G_CON_IMG_ICON_ARROW %>">
        </td>
        <td class="cell_center fontBold">
        ※下記一覧より複写先の対象をチェックして右上の確認ボタンを押してください。
        </td>
    </tr>
    </table>
    <br />

    <table width="550px">
    <tr>
        <td>
            <table class="tbl_radius tbl_shadow tbl_border">
            <tr>
                <td class="cell_header" width="200px" align="center">
	                ◆複写先
                </td>
            </tr>
            </table>
        </td>
        <td width="350px">
            <table align="right" style=" height:23px;">
            <tr>
                <td style="width:80px;" align="center">【背景色】</td>
                <td class="cell_field_orange" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:55px;">&nbsp;：企業</td>
                <td class="cell_field_Bisque" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:70px;">&nbsp;：営業所</td>
                <td class="cell_field_yellow" style="width:15px; border-color:Black;">&nbsp;</td>
                <td style="width:55px;">&nbsp;：店舗</td>
            </tr>
            </table>
        </td>
    </tr>
    </table>
    <br />

    <%If xintKensaku = P_CON_KENSAKU_HAISO Then%>
	<div id="idDisplayMeisai" class="divKensakuFrame" style="width:100%;">

		<!-- 検索条件：配送 -->
        <table id="idTblKensaku" width="100%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="6%">
            <col width="6%">
            <col width="11%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="7%">
            <col width="14%">
        </colgroup>

		<!-- ヘッダ部 -->
        <tr>
	        <td class="cell_header" align="center">
			    複写対象
	        </td>
	        <td class="cell_header" align="center">
    			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Code')">コード</span>
	        </td>
	        <td class="cell_header" align="center">
		        名称
	        </td>
	        <td class="cell_header" align="center">
		        納品曜日
	        </td>
	        <td class=" cell_header_Sun" align="center">
		        日
	        </td>
	        <td class="cell_header" align="center">
		        月
	        </td>
	        <td class="cell_header" align="center">
		        火
	        </td>
	        <td class="cell_header" align="center">
		        水
	        </td>
	        <td class="cell_header" align="center">
		        木
	        </td>
	        <td class="cell_header" align="center">
		        金
	        </td>
	        <td class="cell_header_Sat" align="center">
			    土
	        </td>
	        <td class="cell_header" align="center">
	    		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_HoliDay')">その他休日設定</span>
	        </td>
        </tr>

		<!-- データ部 -->
		<%
		For xIdx = 0 To ubound(apListTbl,2)
		    
		    '区分(企業or営業所or店舗)判定
		    Select Case CInt(apListTbl(P_CON_COL_KBN, xIdx))
		    Case P_CON_KBN_KIGYO      '企業
		        '背景色の設定
		        xBgColor = "cell_field_orange"
		    Case P_CON_KBN_EIGYOSHO      '営業所
		        '背景色の設定
		        xBgColor = "cell_field_Bisque"
		    Case else   '店舗
		        '背景色の設定
		        xBgColor = "cell_field_yellow"
		    End Select
		    
		    '表示行の設定
		    If xintJyoui = P_CON_JYOUI_OFF And CInt(apListTbl(xKobetuSetteiFlg, xIdx)) = 0 _
		        or xintCopyFromIkoFlg = 0 Then
                '「上位の設定情報を表示しない」を選択かつ個別設定なし先の場合
		        xRowSpan = 1
		    Else
		        If CInt(apListTbl(P_CON_COL_PICKING_FLG, xIdx)) = 0 Then
		            'ピッキング日の設定が１件もない
		            xRowSpan = 1
		        Else
		            xRowSpan = 2
		        End If
		    End If

            '追加配送時、通常配送の有無を店舗単位で判定し表示するので
            'キーブレイクを行い企業・営業所行を表示する
            If xintDisplayInfo = P_CON_TUIKA_HAISO Then
                If xOldKigyoCD <> CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) and CInt(apListTbl(P_CON_COL_KBN, xIdx)) <> P_CON_KBN_KIGYO Then
                    '前レコードと企業CDが違うかつ、現レコードが企業データではない場合、企業行を表示
            %>
                    <tr>
                        <!-- 複写対象 -->
                        <td class="cell_field_orange">&nbsp;</td>
                        <!-- 企業名 -->
                        <td class="cell_field cell_field_orange cell_left" colspan="2"><%=apListTbl(P_CON_COL_JYOUI_KIGYO_NM, xIdx) %></td>
                        <!-- 受注日(ヘッダ) -->
                        <td class="cell_header cell_center">
        			        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Jyuchubi')">受注日</span>
                        </td>
                        <td class="cell_field_orange" colspan="8">&nbsp;</td>
                    </tr>
            <%  End If
            
                If (xOldKigyoCD <> CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) or xOldS_EigyoshoCD <> CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx))) and _
                    CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx)) <> 0 and _
                    CInt(apListTbl(P_CON_COL_KBN, xIdx)) = P_CON_KBN_TENPO Then
                    '前レコードと企業CDまたは仕入先営業所CDが違うかつ、営業所CDに所属している店舗の場合、営業所行を表示
            %>
                    <tr>
                        <!-- 複写対象 -->
                        <td class="cell_field_Bisque">&nbsp;</td>
                        <!-- コード -->
                        <td class="cell_field cell_field_Bisque cell_right"><%=apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx) %></td>
                        <!-- 名称 -->
                        <td class="cell_field cell_field_Bisque cell_left"><%=apListTbl(P_CON_COL_JYOUI_NM, xIdx) %></td>
                        <!-- 受注日(ヘッダ) -->
                        <td class="cell_header cell_center">
        			        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Jyuchubi')">受注日</span>
                        </td>
                        <td class="cell_field_Bisque" colspan="8">&nbsp;</td>
                    </tr>
            <%      End If
            End If
		    %>
            <tr>
                <!-- 複写対象 -->
	            <td class="<%=xBgColor %> cell_center" rowspan=<%= xRowSpan %>>
		            <%If CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = aplngCopyFrom_KigyoCD And _
		               CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx)) = aplngCopyFrom_SEigyoshoCD And _
		               CInt(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = apintCopyFrom_TenpoCD And _
		               xintHaiso = apintCopyFrom_HaisoCD Then
        		    '複写元の場合は表示しない%>
    		            <input type="checkbox" name="chkTarget" id="<%=xIdx %>" style="display:none;">
        		    <%Else %>
    		            <input type="checkbox" name="chkTarget" id="<%=xIdx %>" >
                    <%End If %>
            		<input type="hidden" id="hidKubun_<%= xIdx %>"		    value="<%= apListTbl(P_CON_COL_KBN, xIdx) %>">
            		<input type="hidden" id="hidKigyoCD_<%= xIdx %>"		value="<%= apListTbl(P_CON_COL_KIGYO_CD, xIdx) %>">
            		<input type="hidden" id="hidSEigyoshoCD_<%= xIdx %>"	value="<%= apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx) %>">
            		<input type="hidden" id="hidTenpoCD_<%= xIdx %>"		value="<%= apListTbl(P_CON_COL_TENPO_CD, xIdx) %>">
            		<input type="hidden" id="hidHaisoCD_<%= xIdx %>"		value="<%= xintHaiso %>">
            		<input type="hidden" id="hidSelfCD_<%= xIdx %>"		    value="<%= apListTbl(P_CON_COL_COM_CD, xIdx) %>">
            		<input type="hidden" id="hidSelfNm_<%= xIdx %>"		    value="<%= apListTbl(P_CON_COL_COM_NM, xIdx) %>">
            		<input type="hidden" id="hidJyouiNm_<%= xIdx %>"	    value="<%= apListTbl(P_CON_COL_JYOUI_NM, xIdx) %>">
            		<input type="hidden" id="hidJyouiKigyoNm_<%= xIdx %>"	value="<%= apListTbl(P_CON_COL_JYOUI_KIGYO_NM, xIdx) %>">
            		<input type="hidden" id="hidPickingKbnCompare_<%= xIdx %>"	value="<%= apListTbl(P_CON_COL_PICKING_KBN_COMPARE, xIdx) %>">
            		<!--複写元の納品日に対する締時間を設定-->
            		
            		<% 
            		For xWkIdx = 0 To 6
            		    xWkValShimeJikan(xWkIdx) = ""
            		Next
            		'各納品日に配送設定があれば締時間を設定する
            		If apintCopyFrom_Nohinbi_0 <> -1 Then
            		    xWkValShimeJikan(0) = afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(0, apintCopyFrom_Nohinbi_0), xIdx))
            		End If
            		If apintCopyFrom_Nohinbi_1 <> -1 Then
            		    xWkValShimeJikan(1) = afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(1, apintCopyFrom_Nohinbi_1), xIdx))
            		End If
            		If apintCopyFrom_Nohinbi_2 <> -1 Then
            		    xWkValShimeJikan(2) = afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(2, apintCopyFrom_Nohinbi_2), xIdx))
            		End If
            		If apintCopyFrom_Nohinbi_3 <> -1 Then
            		    xWkValShimeJikan(3) = afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(3, apintCopyFrom_Nohinbi_3), xIdx))
            		End If
            		If apintCopyFrom_Nohinbi_4 <> -1 Then
            		    xWkValShimeJikan(4) = afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(4, apintCopyFrom_Nohinbi_4), xIdx))
            		End If
            		If apintCopyFrom_Nohinbi_5 <> -1 Then
            		    xWkValShimeJikan(5) = afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(5, apintCopyFrom_Nohinbi_5), xIdx))
            		End If
            		If apintCopyFrom_Nohinbi_6 <> -1 Then
            		    xWkValShimeJikan(6) = afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(6, apintCopyFrom_Nohinbi_6), xIdx))
            		End If
            		%>
            		
            		<input type="hidden" id="hidCopyToShime_<%= xIdx %>_0"	value="<%= xWkValShimeJikan(0) %>">
            		<input type="hidden" id="hidCopyToShime_<%= xIdx %>_1"	value="<%= xWkValShimeJikan(1) %>">
            		<input type="hidden" id="hidCopyToShime_<%= xIdx %>_2"	value="<%= xWkValShimeJikan(2) %>">
            		<input type="hidden" id="hidCopyToShime_<%= xIdx %>_3"	value="<%= xWkValShimeJikan(3) %>">
            		<input type="hidden" id="hidCopyToShime_<%= xIdx %>_4"	value="<%= xWkValShimeJikan(4) %>">
            		<input type="hidden" id="hidCopyToShime_<%= xIdx %>_5"	value="<%= xWkValShimeJikan(5) %>">
            		<input type="hidden" id="hidCopyToShime_<%= xIdx %>_6"	value="<%= xWkValShimeJikan(6) %>">

	            </td>
                <!-- コード・名称 -->
	            <%
	            If CInt(apListTbl(P_CON_COL_KBN, xIdx)) = P_CON_KBN_KIGYO Then
	            %>
	                <!-- 企業の場合 -->
	                <td class="cell_field <%=xBgColor %> cell_left" colspan=2 rowspan=<%= xRowSpan %>>
                        <%=apListTbl(P_CON_COL_COM_NM, xIdx) %>
	                </td>
	            <%Else %>
	                <!-- 営業所or店舗の場合 -->
	                <td class="cell_field <%=xBgColor %> cell_right" rowspan=<%= xRowSpan %>>
                        <%=apListTbl(P_CON_COL_COM_CD, xIdx) %>
	                </td>
	                <td class="cell_field <%=xBgColor %> cell_left" rowspan=<%= xRowSpan %>>
                        <%=apListTbl(P_CON_COL_COM_NM, xIdx) %>
	                </td>
	            <%End If %>
                <!-- 受注日(ヘッダ) -->
                <td class="cell_header cell_center">
        			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Jyuchubi')">受注日</span>
                </td>

		        <%If xintJyoui = P_CON_JYOUI_OFF And CInt(apListTbl(xKobetuSetteiFlg, xIdx)) = 0 Then %>
<!-- 「上位の設定情報を表示しない」を選択かつ個別設定なし先の場合 -->
                        <%If xintDisplayInfo = P_CON_TUJYO_HAISO Then %>
	                        <td class="cell_field <%=xBgColor %> cell_left" colspan=8>
	                            <% If CInt(apListTbl(P_CON_COL_KBN, xIdx)) <> P_CON_KBN_KIGYO Then %>
                                    ※<%=apListTbl(P_CON_COL_JYOUI_NM, xIdx) %>の設定と同じになります。
	                            <% End If%>
                            </td>
                        <%Else %>
	                        <td class="cell_field <%=xBgColor %> cell_left" colspan=7>
	                            <% If CInt(apListTbl(P_CON_COL_KBN, xIdx)) <> P_CON_KBN_KIGYO _
	                                And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 0 Then 
	                                '企業設定の場合 Or 通常配送に個別設定がある場合は空白表示%>
                                    ※<%=apListTbl(P_CON_COL_JYOUI_NM, xIdx) %>の設定と同じになります。
	                            <% End If%>
                            </td>
                            <!-- その他休日設定 -->
                            <td class="cell_field <%=xBgColor %> cell_center" rowspan=<%= xRowSpan %>>
                                <%'※追加設定複写時 And 追加の個別設定が存在しない →空白表示 %>
                            </td>
                        <%End If %>
                    </tr>
                <%Else %>
<!-- 上記以外 -->
	                    <!-- 日～土曜(受注日) -->
	                    <%For xYobiCnt = 0 to 6 %>
		                    <td class="cell_field <%=xBgColor %> cell_center">
                                <%=afPastDayCast(xYobiCnt, apListTbl(P_CON_COL_NOHINBI_1 + xYobiCnt, xIdx)) %>
	                        </td>
	                    <%Next %>
                        <!-- その他休日設定 -->
                        <td class="cell_field <%=xBgColor %> cell_center" rowspan=<%= xRowSpan %>>
                             <%If xintDisplayInfo = P_CON_TUIKA_HAISO And CInt(apListTbl(P_CON_COL_TUIKA_KOBETU_FLG, xIdx)) = 0 Then 
                                '追加設定複写時 And 追加の個別設定が存在しない →空白表示
                              Else
                            %>
                                <%If apintSearchHolidayListCnt > 0 Then %>
                                    <%xTopFlg = True
                                    For xIdxHD = 0 To Ubound(apstrSearchHolidayList, 2)
                                        If CInt(apListTbl(P_CON_COL_HOLIDAY_HAISO_FLG, xIdx)) = 0 Then
                                            '自身のデータを取得
                                            If Clng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = Clng(apstrSearchHolidayList(P_CON_COL_HD_KIGYO_CD, xIdxHD)) and _
                                               CInt(apListTbl(P_CON_COL_EIGYOSHO_CD, xIdx)) = CInt(apstrSearchHolidayList(P_CON_COL_HD_EIGYOSHO_CD, xIdxHD)) and _
                                               CInt(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = CInt(apstrSearchHolidayList(P_CON_COL_HD_TENPO_CD, xIdxHD)) Then %>
                                                <%=afHoliDayCast(apstrSearchHolidayList(P_CON_COL_HD_WEEK, xIdxHD), apstrSearchHolidayList(P_CON_COL_HD_YOBI, xIdxHD), xTopFlg) %>
                                                <%xTopFlg = false
                                            End If 
                                        ElseIf CInt(apListTbl(P_CON_COL_HOLIDAY_HAISO_FLG, xIdx)) = 1 Then
                                            '上位営業所のデータを取得
                                            If Clng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = Clng(apstrSearchHolidayList(P_CON_COL_HD_KIGYO_CD, xIdxHD)) and _
                                               CInt(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx)) = CInt(apstrSearchHolidayList(P_CON_COL_HD_EIGYOSHO_CD, xIdxHD)) and _
                                               CInt(apstrSearchHolidayList(P_CON_COL_HD_TENPO_CD, xIdxHD)) = 0 Then %>
                                                <%=afHoliDayCast(apstrSearchHolidayList(P_CON_COL_HD_WEEK, xIdxHD), apstrSearchHolidayList(P_CON_COL_HD_YOBI, xIdxHD), xTopFlg) %>
                                                <%xTopFlg = false
                                            End If 
                                        Else
                                            '上位企業のデータを取得
                                            If Clng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = Clng(apstrSearchHolidayList(P_CON_COL_HD_KIGYO_CD, xIdxHD)) and _
                                               CInt(apstrSearchHolidayList(P_CON_COL_HD_EIGYOSHO_CD, xIdxHD)) = 0 and _
                                               CInt(apstrSearchHolidayList(P_CON_COL_HD_TENPO_CD, xIdxHD)) = 0 Then %>
                                                <%=afHoliDayCast(apstrSearchHolidayList(P_CON_COL_HD_WEEK, xIdxHD), apstrSearchHolidayList(P_CON_COL_HD_YOBI, xIdxHD), xTopFlg) %>
                                                <%xTopFlg = false
                                            End If %>
                                        
                                        <%End If %>
                                    <%Next %>
                                <%End If %>
                            <%End If %>
                        </td>
                    </tr>
                    <%If xRowSpan = 2 Then%>
                        <!-- ピッキング日に設定がある場合 -->
                        <tr>
	                        <!-- ピッキング日(ヘッダ) -->
	                        <td class="cell_header cell_center">
            			        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Pickingbi')">ピッキング日</span>
	                        </td>
	                        <!-- 日～土曜(ピッキング日) -->
	                        <%For xYobiCnt = 0 to 6 %>
		                        <td class="cell_field cell_center">
                                    <%=afPastDayCast(xYobiCnt, apListTbl(P_CON_COL_PICKINGBI_1 + xYobiCnt, xIdx)) %>
	                            </td>
	                        <%Next %>
                        </tr>
                    <%End If%>
                <%End If
                
                xOldKigyoCD         = CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx))
                xOldS_EigyoshoCD    = CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx))
                %>
        <%Next %>
        </table>
    </div>
    <%Else %>
	<div id="idDisplayMeisai" class="divKensakuFrame" style="width:87%;">
		<!-- 検索条件：締時間 -->
        <table id="idTblKensaku" width="100%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="7%">
            <col width="7%">
            <col width="15%">
            <col width="8%">
            <col width="8%">
            <col width="8%">
            <col width="8%">
            <col width="8%">
            <col width="8%">
            <col width="8%">
            <col width="8%">
        </colgroup>

		<!-- ヘッダ部 -->
        <tr>
	        <td class="cell_header" align="center">
			    複写対象
	        </td>
	        <td class="cell_header" align="center">
    			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Code')">コード</span>
	        </td>
	        <td class="cell_header" align="center">
		        名称
	        </td>
	        <td class="cell_header" align="center">
		        受注曜日
	        </td>
	        <td class=" cell_header_Sun" align="center">
		        日
	        </td>
	        <td class="cell_header" align="center">
		        月
	        </td>
	        <td class="cell_header" align="center">
		        火
	        </td>
	        <td class="cell_header" align="center">
		        水
	        </td>
	        <td class="cell_header" align="center">
		        木
	        </td>
	        <td class="cell_header" align="center">
		        金
	        </td>
	        <td class="cell_header_Sat" align="center">
			    土
	        </td>
        </tr>

		<!-- データ部 -->
		<%
		For xIdx = 0 To ubound(apListTbl,2)
		    '区分(企業or営業所or店舗)判定
		    Select Case apListTbl(P_CON_COL_KBN, xIdx)
		    Case P_CON_KBN_KIGYO      '企業
		        '背景色の設定
		        xBgColor = "cell_field_orange"
		    Case P_CON_KBN_EIGYOSHO      '営業所
		        '背景色の設定
		        xBgColor = "cell_field_Bisque"
		    Case else   '店舗
		        '背景色の設定
		        xBgColor = "cell_field_yellow"
		    End Select

            '追加配送時、通常配送の有無を店舗単位で判定し表示するので
            'キーブレイクを行い企業・営業所行を表示する
            If xintDisplayInfo = P_CON_TUIKA_HAISO Then
                If xOldKigyoCD <> CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) and CInt(apListTbl(P_CON_COL_KBN, xIdx)) <> P_CON_KBN_KIGYO Then
                    '前レコードと企業CDが違うかつ、現レコードが企業データではない場合、企業行を表示
            %>
                    <tr>
                        <!-- 複写対象 -->
                        <td class="cell_field_orange">&nbsp;</td>
                        <!-- 企業名 -->
                        <td class="cell_field cell_field_orange cell_left" colspan="2"><%=apListTbl(P_CON_COL_JYOUI_KIGYO_NM, xIdx) %></td>
                        <!-- 受注締時間(ヘッダ) -->
                        <td class="cell_header cell_center">
    			            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_JyuchuShimejikan')">受注締時間</span>
                        </td>
                        <td class="cell_field_orange" colspan="7">&nbsp;</td>
                    </tr>
            <%  End If
            
                If (xOldKigyoCD <> CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) or xOldS_EigyoshoCD <> CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx))) and _
                    CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx)) <> 0 and _
                    CInt(apListTbl(P_CON_COL_KBN, xIdx)) = P_CON_KBN_TENPO Then
                    '前レコードと企業CDまたは仕入先営業所CDが違うかつ、営業所CDに所属している店舗の場合、営業所行を表示
            %>
                    <tr>
                        <!-- 複写対象 -->
                        <td class="cell_field_Bisque">&nbsp;</td>
                        <!-- コード -->
                        <td class="cell_field cell_field_Bisque cell_right"><%=apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx) %></td>
                        <!-- 名称 -->
                        <td class="cell_field cell_field_Bisque cell_left"><%=apListTbl(P_CON_COL_JYOUI_NM, xIdx) %></td>
                        <!-- 受注締時間(ヘッダ) -->
                        <td class="cell_header cell_center">
    			            <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_JyuchuShimejikan')">受注締時間</span>
                        </td>
                        <td class="cell_field_Bisque" colspan="7">&nbsp;</td>
                    </tr>
            <%      End If
            End If
		    
		%>
            <tr>
                <!-- 設定 -->
		        <td class="<%=xBgColor %> cell_center">
		            <%If CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = aplngCopyFrom_KigyoCD And _
		               CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx)) = aplngCopyFrom_SEigyoshoCD And _
		               CInt(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = apintCopyFrom_TenpoCD And _
		               xintHaiso = apintCopyFrom_HaisoCD Then
        		    '複写元の場合は表示しない%>
    		            <input type="checkbox" name="chkTarget" id="<%=xIdx %>" style="display:none;">
        		    <%Else %>
    		            <input type="checkbox" name="chkTarget" id="<%=xIdx %>" >
                    <%End If %>

            		<input type="hidden" id="hidKubun_<%= xIdx %>"		    value="<%= apListTbl(P_CON_COL_KBN, xIdx) %>">
            		<input type="hidden" id="hidKigyoCD_<%= xIdx %>"		value="<%= apListTbl(P_CON_COL_KIGYO_CD, xIdx) %>">
            		<input type="hidden" id="hidSEigyoshoCD_<%= xIdx %>"	value="<%= apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx) %>">
            		<input type="hidden" id="hidTenpoCD_<%= xIdx %>"		value="<%= apListTbl(P_CON_COL_TENPO_CD, xIdx) %>">
            		<input type="hidden" id="hidHaisoCD_<%= xIdx %>"		value="<%= xintHaiso %>">
            		<input type="hidden" id="hidSelfNm_<%= xIdx %>"		    value="<%= apListTbl(P_CON_COL_COM_NM, xIdx) %>">
            		<input type="hidden" id="hidJyouiNm_<%= xIdx %>"	    value="<%= apListTbl(P_CON_COL_JYOUI_NM, xIdx) %>">
            		<input type="hidden" id="hidJyouiKigyoNm_<%= xIdx %>"	value="<%= apListTbl(P_CON_COL_JYOUI_KIGYO_NM, xIdx) %>">
		        </td>
                <!-- コード・名称 -->
		        <%
		        If apListTbl(P_CON_COL_KBN, xIdx) = P_CON_KBN_KIGYO Then
		        %>
		            <!-- 企業の場合 -->
		            <td class="cell_field <%=xBgColor %> cell_left" colspan=2>
                        <%=apListTbl(P_CON_COL_COM_NM, xIdx) %>
		            </td>
		        <%Else %>
		            <!-- 営業所or店舗の場合 -->
		            <td class="cell_field <%=xBgColor %> cell_right">
                        <%=apListTbl(P_CON_COL_COM_CD, xIdx) %>
		            </td>
		            <td class="cell_field <%=xBgColor %> cell_left">
                        <%=apListTbl(P_CON_COL_COM_NM, xIdx) %>
		            </td>
		        <%End If %>
	            <!-- 受注曜日(ヘッダ) -->
	            <td class="cell_header cell_center">
    			    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_JyuchuShimejikan')">受注締時間</span>
	            </td>

		        <%If xintJyoui = P_CON_JYOUI_OFF And apListTbl(xKobetuSetteiFlg, xIdx) = 0 Then %>
<!-- 「上位の設定情報を表示しない」を選択かつ個別設定なし先の場合 -->
                    <td class="cell_field <%=xBgColor %> cell_left" colspan=7>
                        <% If CInt(apListTbl(P_CON_COL_KBN, xIdx)) <> P_CON_KBN_KIGYO _
                            And Not (xintDisplayInfo = P_CON_TUIKA_HAISO And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 1) Then 
	                        '企業設定の場合 Or (追加締時間複写時 And 通常配送に個別設定がある場合)は空白表示%>
                            ※<%=apListTbl(P_CON_COL_JYOUI_NM, xIdx) %>の設定と同じになります。
                        <% End If%>
                    </td>
                <%Else %>
<!-- 上記以外 -->
	                <!-- 日～土曜 -->
	                <%For xYobiCnt = 0 to 6 %>
		                <td class="cell_field <%=xBgColor %> cell_center">
                            <%=afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + xYobiCnt, xIdx)) %>
	                    </td>
	                <%Next %>
		        <%End If %>
            </tr>
        <%
            xOldKigyoCD         = CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx))
            xOldS_EigyoshoCD    = CLng(apListTbl(P_CON_COL_S_EIGYOSHO_CD, xIdx))

        Next %>
        </table>
    </div>
    <%End If %>

<%
End Sub
%>

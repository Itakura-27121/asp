<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
	Dim xstrArrTenpo
	Dim xstrOtherTenpo
	
	xstrArrTenpo = Split(xstrTenpoNm, ",")
	xstrOtherTenpo = ""
	If UBound(xstrArrTenpo) > 0 and Trim(xstrArrTenpo(0)) <> "選択無し"Then
	    '店舗が複数選択 and 選択無しを含まない
    	xstrOtherTenpo = "　その他" & UBound(xstrArrTenpo) & "店舗"
    End If
	
	%>
    <div id="divInfo" class="divKensakuFrame" style="height:auto; width:850px; padding:10px;">
        <table width="100%">
        <colgroup>
		    <col width="13%" />
		    <col width="2%" />
		    <col width="35%" />
		    <col width="13%" />
		    <col width="2%" />
		    <col width="35%" />
		    <col />
        </colgroup>
        <tr>
            <td class="cell_left">企業名</td>
            <td class="cell_left">：</td>
	        <td class="cell_left"><%= xstrKigyoNm %></td>
            <td class="cell_left">営業所名</td>
            <td class="cell_left">：</td>
	        <td class="cell_left"><%= xstrEigyoshoNm %></td>
        </tr>
        <tr>
            <td class="cell_left">店舗名</td>
            <td class="cell_left">：</td>
	        <td class="cell_left"><%= xstrArrTenpo(0) %><%= xstrOtherTenpo%></td>
            <td class="cell_left">配送パターン</td>
            <td class="cell_left">：</td>
	        <td class="cell_left"><%= xstrHaisoNm %></td>
        </tr>
        </table>

	    <%
	    'ページ遷移用hidden項目 
	    %>
	    <input type="hidden" id="hidKigyo"		    value="<%= xlngKigyo %>" />
	    <input type="hidden" id="hidKigyoNm"		value="<%= xstrKigyoNm %>" />
	    <input type="hidden" id="hidEigyosho"		value="<%= xlngEigyosho %>" />
	    <input type="hidden" id="hidEigyoshoNm"		value="<%= xstrEigyoshoNm %>" />
	    <input type="hidden" id="hidTenpo"		    value="<%= xstrTenpo %>" />
	    <input type="hidden" id="hidTenpoNm"		value="<%= xstrTenpoNm %>" />
	    <input type="hidden" id="hidHaiso"		    value="<%= xintHaiso %>" />
	    <input type="hidden" id="hidHaisoNm"		value="<%= xstrHaisoNm %>" />
	    <input type="hidden" id="hidKobetu" 		value="<%= xintKobetu %>" />
	    <input type="hidden" id="hidJyoui"  		value="<%= xintJyoui %>" />
	    <input type="hidden" id="hidTorihiki"		value="<%= xintTorihiki %>" />
	    <input type="hidden" id="hidKensaku"		value="<%= xintKensaku %>" />
	    <input type="hidden" id="hidDisplayInfo"	value="<%= xintDisplayInfo %>" />
	    <input type="hidden" id="hidUseTuikaHaisoKbn" value="<%= xintUseTuikaHaisoKbn %>" />
		
    </div>
	<br>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main()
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
	Dim xVisibleBtn         'ボタン表示スタイル
	Dim xTopFlg
	Dim xTblWidth
	
	Dim xKobetuSetteiFlg    '通常配送:個別設定ﾌﾗｸﾞ　追加配送:個別設定フラグ(追加配送)

    If xintDisplayInfo = P_CON_TUJYO_HAISO Then
        '通常配送
        xKobetuSetteiFlg = P_CON_COL_KOBETUSETTEI_FLG
    Else
        '追加配送
        xKobetuSetteiFlg = P_CON_COL_TUIKA_KOBETU_FLG
    End If
    
    If xintUseTuikaHaisoKbn = 0 Then
        xTblWidth = "1200px"
    Else
        xTblWidth = "1250px"
    End If
%>
	<%
	Call asCreateHtml_Meisai_Search_Header()
	%>
	<div id="idDisplayMeisai" style="width:<%=xTblWidth%>;">

    <%If xintKensaku = P_CON_KENSAKU_HAISO Then%>
		<!-- 検索条件：配送 -->
        <table width="99%" class="tbl_radius tbl_shadow tbl_border">
        <colgroup>
            <col width="6%" />
            <col width="6%" />
            <col width="11%" />
            <col width="7%" />
            <col width="7%" />
            <col width="7%" />
            <col width="7%" />
            <col width="7%" />
            <col width="7%" />
            <col width="7%" />
            <col width="7%" />
            <col width="14%" />
            <%If xintUseTuikaHaisoKbn = 1 Then %>
                <col width="7%" />
            <%End If %>
        </colgroup>

		<!-- ヘッダ部 -->
        <tr>
	        <td class="cell_header" align="center" nowrap>
    			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Normal_Juchu')">通常受注</span>
	        </td>
	        <td class="cell_header" align="center" nowrap>
	    		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Code')">コード</span>
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        名称
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        納品曜日
	        </td>
	        <td class=" cell_header_Sun" align="center" nowrap>
		        日
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        月
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        火
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        水
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        木
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        金
	        </td>
	        <td class="cell_header_Sat" align="center" nowrap>
			    土
	        </td>
	        <td class="cell_header" align="center" nowrap>
	    		<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_HoliDay')">その他休日設定</span>
	        </td>
            <%If xintUseTuikaHaisoKbn = 1 Then %>
	            <td class="cell_header" align="center" nowrap>
	    		    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Add_Juchu')">即受け追加受注</span>
	            </td>
	        <%End If %>
        </tr>

		<!-- データ部 -->
		<%
		For xIdx = 0 To ubound(apListTbl,2)
		    '区分(企業or営業所or店舗)判定
	        xVisibleBtn = "visible"
		    Select Case CInt(apListTbl(P_CON_COL_KBN, xIdx))
		    Case P_CON_KBN_KIGYO      '企業
		        '背景色の設定
		        xBgColor = "cell_field_orange"
		        '設定ボタン表示切替
		        If afIsExistSelect(xlngEigyosho) = 1 or afIsExistSelect(xstrTenpo) = 1 Then
		            '営業所or店舗が指定されている場合、ボタン非表示
    		        xVisibleBtn = "hidden"
    		    End If
		    Case P_CON_KBN_EIGYOSHO      '営業所
		        '背景色の設定
		        xBgColor = "cell_field_Bisque"
		        '設定ボタン表示切替
		        If afIsExistSelect(xstrTenpo) = 1 Then 
		            '店舗が指定されている場合、ボタン非表示
    		        xVisibleBtn = "hidden"
    		    End If
		    Case else   '店舗
		        '背景色の設定
		        xBgColor = "cell_field_yellow"
		    End Select
		    
		    '表示行の設定
		    If xintJyoui = P_CON_JYOUI_OFF And CInt(apListTbl(xKobetuSetteiFlg, xIdx)) = 0 Then
                '「上位の設定情報を表示しない」を選択かつ個別設定なし先の場合
		        xRowSpan = 1
		    Else
		        If CInt(apListTbl(P_CON_COL_PICKING_FLG, xIdx)) = 0 Then
		            'ピッキング日の設定が１件もない
		            xRowSpan = 2
		        Else
		            xRowSpan = 3
		        End If
		    End If
		    %>
            <tr>
                <!-- 通常受注 -->
	            <td class="<%=xBgColor %> cell_center" rowspan=<%= xRowSpan %>>
	                <%
	                If CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 1 Then
	                %>
                        <img src="<% = G_CON_IMG_BTN_SETTING_MODIFY %>" id="SetteiSyusei_<%= xIdx %>" name="btnTujyoSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="設定修正"
						        onclick="asOpenPopupHaisoSettei(this, 0);" />
				    <%Else %>
                        <img src="<% = G_CON_IMG_BTN_SEPARATE_SETTING %>" id="KobetuSettei_<%= xIdx %>" name="btnTujyoSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="個別設定"
						        onclick="asOpenPopupHaisoSettei(this, 1);" />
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
                        <%Else 
                            '追加配送時は休日設定を表示する%>
	                        <td class="cell_field <%=xBgColor %> cell_left" colspan=7>
	                            <% If CInt(apListTbl(P_CON_COL_KBN, xIdx)) <> P_CON_KBN_KIGYO _
	                                And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 0 Then 
	                                '企業設定の場合 Or 通常配送に個別設定がある場合は空白表示%>
                                    ※<%=apListTbl(P_CON_COL_JYOUI_NM, xIdx) %>の設定と同じになります。
	                            <% End If%>
                            </td>
                            <!-- その他休日設定 -->
                            <td class="cell_field <%=xBgColor %> cell_center" rowspan=<%= xRowSpan %>>
                                <%If apintSearchHolidayListCnt > 0 And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 0 Then 
                                '通常配送に個別設定が存在しない場合のみ表示する
                                %>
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
                            </td>
		                <%End If %>
                        <%If xintUseTuikaHaisoKbn = 1 Then %>
                            <!-- 即受け追加受注 -->
	                        <td class="<%=xBgColor %> cell_center" rowspan=<%= xRowSpan %>>
	                            <%
	                            If CInt(apListTbl(P_CON_COL_TUIKA_ENABLEKIGYO_FLG, xIdx)) = 1 And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 1 Then
	                            '追加配送設定が可能な企業の場合 かつ 通常設定が存在する場合のみボタンを表示する
	                            %>
	                                <%
	                                If CInt(apListTbl(P_CON_COL_TUIKA_KOBETU_FLG, xIdx)) = 1 Then
	                                %>
                                        <img src="<% = G_CON_IMG_BTN_SETTING_MODIFY %>" id="SetteiSyusei_<%= xIdx %>" name="btnTuikaSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="設定修正"
						                        onclick="asOpenPopupHaisoSettei(this, 0);" />
				                    <%Else %>
                                        <img src="<% = G_CON_IMG_BTN_SEPARATE_SETTING %>" id="KobetuSettei_<%= xIdx %>" name="btnTuikaSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="個別設定"
						                        onclick="asOpenPopupHaisoSettei(this, 1);" />
				                    <%End If %>
				                <%End If %>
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
                            <%If xintDisplayInfo = P_CON_TUIKA_HAISO And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 1 _
                               And CInt(apListTbl(P_CON_COL_TUIKA_KOBETU_FLG, xIdx)) = 0Then 
                                '追加設定表示時 And 追加の個別設定が存在しない And 通常配送に個別設定が存在する→空白表示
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
                        <%If xintUseTuikaHaisoKbn = 1 Then %>
                            <!-- 即受け追加受注 -->
	                        <td class="<%=xBgColor %> cell_center" rowspan=<%= xRowSpan %>>
	                            <%
	                            If CInt(apListTbl(P_CON_COL_TUIKA_ENABLEKIGYO_FLG, xIdx)) = 1 And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 1 Then
	                            '追加配送設定が可能な企業の場合 かつ 通常設定が存在する場合のみボタンを表示する
	                            %>
	                                <%
	                                If CInt(apListTbl(P_CON_COL_TUIKA_KOBETU_FLG, xIdx)) = 1 Then
	                                %>
                                        <img src="<% = G_CON_IMG_BTN_SETTING_MODIFY %>" id="SetteiSyusei_<%= xIdx %>" name="btnTuikaSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="設定修正"
						                        onclick="asOpenPopupHaisoSettei(this, 0);" />
				                    <%Else %>
                                        <img src="<% = G_CON_IMG_BTN_SEPARATE_SETTING %>" id="KobetuSettei_<%= xIdx %>" name="btnTuikaSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="個別設定"
						                        onclick="asOpenPopupHaisoSettei(this, 1);" />
				                    <%End If %>
				                <%End If %>
	                        </td>
	                    <%End If %>
                    </tr>
                    <tr>
	                    <!-- 受注締時間(ヘッダ) -->
	                    <td class="cell_header cell_center">
        			        <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_JyuchuShimejikan')">受注締時間</span>
	                    </td>
	                    <!-- 日～土曜(受注締時間) -->
	                    <%For xYobiCnt = 0 to 6 %>
		                    <td class="cell_field cell_center">
		                        <%If IsNull(apListTbl(P_CON_COL_NOHINBI_1 + xYobiCnt, xIdx)) = false Then %>
		                            <%If CInt(apListTbl(P_CON_COL_NOHINBI_1 + xYobiCnt, xIdx)) > -1 And CInt(apListTbl(P_CON_COL_NOHINBI_1 + xYobiCnt, xIdx)) < 15 Then %>
                                        <%=afShimejikanCast(apListTbl(P_CON_COL_SHIMEJIKAN_1 + afSelected_YobiGet(xYobiCnt, apListTbl(P_CON_COL_NOHINBI_1 + xYobiCnt, xIdx)), xIdx)) %>
	                                <%End If %>
                                <%End If %>
	                        </td>
	                    <%Next %>
                    </tr>
                    <%If xRowSpan = 3 Then%>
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
                <%End If%>
        <%Next %>
        </table>
    <%Else %>
		<!-- 検索条件：締時間 -->
        <table width="90%" class="tbl_radius tbl_shadow tbl_border">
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
            <%If xintUseTuikaHaisoKbn = 1 Then %>
                <col width="7%">
            <%End If %>
        </colgroup>

		<!-- ヘッダ部 -->
        <tr>
	        <td class="cell_header" align="center" nowrap>
    			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Normal_Juchu')">通常受注</span>
	        </td>
	        <td class="cell_header" align="center" nowrap>
    			<span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Code')">コード</span>
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        名称
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        受注曜日
	        </td>
	        <td class=" cell_header_Sun" align="center" nowrap>
		        日
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        月
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        火
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        水
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        木
	        </td>
	        <td class="cell_header" align="center" nowrap>
		        金
	        </td>
	        <td class="cell_header_Sat" align="center" nowrap>
			    土
	        </td>
            <%If xintUseTuikaHaisoKbn = 1 Then %>
	            <td class="cell_header" align="center" nowrap>
	    		    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'HS_Add_Juchu')">即受け追加受注</span>
	            </td>
	        <%End If %>
        </tr>

		<!-- データ部 -->
		<%
		For xIdx = 0 To ubound(apListTbl,2)
		    '区分(企業or営業所or店舗)判定
	        xVisibleBtn = "visible"
		    Select Case apListTbl(P_CON_COL_KBN, xIdx)
		    Case P_CON_KBN_KIGYO      '企業
		        '背景色の設定
		        xBgColor = "cell_field_orange"
		        '設定ボタン表示切替
		        If afIsExistSelect(xlngEigyosho) = 1 or afIsExistSelect(xstrTenpo) = 1 Then
		            '営業所or店舗が指定されている場合、ボタン非表示
    		        xVisibleBtn = "hidden"
    		    End If
		    Case P_CON_KBN_EIGYOSHO      '営業所
		        '背景色の設定
		        xBgColor = "cell_field_Bisque"
		        '設定ボタン表示切替
		        If afIsExistSelect(xstrTenpo) = 1 Then 
		            '店舗が指定されている場合、ボタン非表示
    		        xVisibleBtn = "hidden"
    		    End If
		    Case else   '店舗
		        '背景色の設定
		        xBgColor = "cell_field_yellow"
		    End Select
		    
		    
		%>
            <tr>
                <!-- 通常受注 -->
		        <td class="<%=xBgColor %> cell_center">
		            <%
		            If apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx) = 1 Then
    	            %>
                        <img src="<% = G_CON_IMG_BTN_SETTING_MODIFY %>" id="SetteiSyusei_<%=xIdx%>" name="btnTujyoSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="設定修正"
							    onclick="asOpenPopupShimejikanSettei(this, 0);" />
					<%Else %>
                        <img src="<% = G_CON_IMG_BTN_SEPARATE_SETTING %>" id="KobetuSettei_<%=xIdx%>" name="btnTujyoSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="個別設定"
							    onclick="asOpenPopupShimejikanSettei(this, 1);" />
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
	                        '企業設定の場合 Or 追加締時間検索時に通常配送に個別設定がある場合は空白表示%>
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
                <%If xintUseTuikaHaisoKbn = 1 Then %>
                    <!-- 即受け追加受注 -->
                    <td class="<%=xBgColor %> cell_center">
                        <%
	                    If CInt(apListTbl(P_CON_COL_TUIKA_ENABLEKIGYO_FLG, xIdx)) = 1 And CInt(apListTbl(P_CON_COL_KOBETUSETTEI_FLG, xIdx)) = 1 Then
	                        '追加配送設定が可能な企業の場合 かつ 通常設定が存在する場合のみボタンを表示する
	                    %>
                            <%
                            If CInt(apListTbl(P_CON_COL_TUIKA_KOBETU_FLG, xIdx)) = 1 Then
                            %>
                                <img src="<% = G_CON_IMG_BTN_SETTING_MODIFY %>" id="SetteiSyusei_<%=xIdx%>" name="btnTuikaSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="設定修正"
				                        onclick="asOpenPopupShimejikanSettei(this, 0);" />
		                    <%Else %>
                                <img src="<% = G_CON_IMG_BTN_SEPARATE_SETTING %>" id="KobetuSettei_<%=xIdx%>" name="btnTuikaSettei" class="img_button" style="visibility:<%=xVisibleBtn%>;" alt="個別設定"
				                        onclick="asOpenPopupShimejikanSettei(this, 1);" />
		                    <%End If %>
		                <%End If %>
                    </td>
                <%End If %>
            </tr>
        <%Next %>
        </table>
    <%End If %>

    </div>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'*              : Rev 15.3.26 文言変更・追加対応 by 内田
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
		
	'--- 現在ページ
	xPage = clng(aplngDispPage)
	'--- 総ページ数
	xPageMax = (clng(apintMeisaiAllCnt) + clng(aplngMeisaiDispCnt) - 1) \ clng(aplngMeisaiDispCnt)
	If xPage > 1 Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xPage < xPageMax Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

%>
	<div id="divPageButtons">

		<table style="width:1020px;">
		<colgroup>
			<col width="350px">
			<col width="500px">
			<col width="170px">
		</colgroup>
		<tr>
            <td>
                <table align="left" style=" height:23px;">
                <tr>
                    <td style="width:70px;" align="left">【背景色】</td>
                    <td class="cell_field_orange" style="width:15px; border-color:Black;">&nbsp;</td>
                    <td style="width:55px;">&nbsp;：企業</td>
                    <td class="cell_field_Bisque" style="width:15px; border-color:Black;">&nbsp;</td>
                    <td style="width:70px;">&nbsp;：営業所</td>
                    <td class="cell_field_yellow" style="width:15px; border-color:Black;">&nbsp;</td>
                    <td style="width:55px;">&nbsp;：店舗</td>
                </tr>
                </table>
            </td>
			<td class="cell_center">
				<table>
				<col width="10%">
				<col width="10%">
				<col />
				<col width="10%">
				<col width="10%">
				<tr>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="afPageMove(this);" />
					</td class="cell_center">
					<td>
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center" nowrap>
						<select id="selPage" class="selNum3" onchange="afPageMove(this);">
						<%
						For xIdx = 1 To xPageMax
						%>	
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
						<%
						Next
						%>
						</select>
						/ <%=xPageMax%>ページ&nbsp;&nbsp;（<%=apintMeisaiAllCnt%>件）
					</td>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="afPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>
			<td class="cell_right">
				表示件数
				<select id="selMeisaiDispCnt" class="selNum3" onchange="afPageMove(this);">
				<%
				For xIdx = 0 To UBound(aparrDisplayCount)	'asChange_DisplayCount()
				%>
					<option value="<% = aparrDisplayCount(xIdx) %>" <% = cfCompareToSelected(aplngMeisaiDispCnt, aparrDisplayCount(xIdx)) %>><% = aparrDisplayCount(xIdx) %></option>
				<%
				Next
				%>
				</select>
				件
			</td>
		</tr>
		</table>

		<%'ページ遷移用hidden項目 %>
		<input type="hidden" id="hidPageMax"		value="<%= xPageMax %>">
		<input type="hidden" id="hidMeisaiAllCnt"	value="<%= apintMeisaiAllCnt %>">
        <input type="hidden" id="hidRcdNumber"      value="<%= apintRcdNumber %>"
	</div>
        
    <%If xintDisplayInfo = P_CON_TUIKA_HAISO Then %>
        <table>
        <tr>
            <td>
                <div id="divInfo2" class="divKensakuFrame_tmf870" style="height:auto; width:220px;vertical-align:text-bottom; text-align:center;" nowrap>
                    即受け追加受注設定中
                </div>
            </td>
            <td class="cell_left forMessage" style="padding:5px;">
                ※即受け追加受注設定を行う場合は、一番右端の[即受け追加受注]の<br />　「設定修正」もしくは[個別設定」ボタンを押してください。
            </td>
        </tr>
        </table>
    <%End If %>
	<br />
<%
End Sub
%>

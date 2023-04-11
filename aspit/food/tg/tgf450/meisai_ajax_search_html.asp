<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************

	'--------------------------------------------------
	' Javascript読み込み
	'--------------------------------------------------
''	Call asCreateJavascriptHtml_AjaxMeisai()
	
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
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 21.12.23 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'************************************************************************
	Dim xDate
	Dim xHTaishoNm
	Dim xDispInputTani
    Dim xIndexWidth
    Dim xCoronWidth
    Dim xCodeWidth
    Dim xNameWidth
    xIndexWidth = 7
    xCoronWidth = 1
	xCodeWidth = 4
    xNameWidth = 19

	xDate = Year(xstrHaikiDate) & "年" & Month(xstrHaikiDate) & "月" & Day(xstrHaikiDate) & "日 (" & WeekDayName(Weekday(xstrHaikiDate), True) & ")"
    If xintHaikiTaisho = P_CON_HAIKI_TAISHO_MENU Then
        xHTaishoNm = "メニュー"
    Else
        xHTaishoNm = "食材・半製品"
    End If
    
    If xintInputTani = P_CON_MEISAI_TANI_CHORI Then
        xDispInputTani = "調理単位で入力中"
    Else
        xDispInputTani = "単価単位で入力中"
    End If

	%>
	<div style="width: 900px; display: flex;justify-content: space-between; align-items: flex-start;">
        <div id="divInfo" class="divKensakuFrame" style="height:auto; width:720px; padding:10px;">
            <table width="100%">

            <tr>
	            <td class="cell_left"  width="<% = xIndexWidth %>%">廃棄日</td>
	            <td class="cell_right" width="<% = xCoronWidth %>%">：</td>
		        <td class="cell_left"  width="<% = xCodeWidth + xNameWidth %>%" colspan="2"><%=xDate %></td>
	            <td class="cell_left"  width="<% = xIndexWidth %>%">廃棄対象</td>
	            <td class="cell_right" width="<% = xCoronWidth %>%">：</td>
		        <td class="cell_left"  width="<% = xCodeWidth + xNameWidth %>%" colspan="2"><%=xHTaishoNm %></td>
            </tr>
            <tr>
	            <td class="cell_left"  width="<% = xIndexWidth %>%">店舗</td>
	            <td class="cell_right" width="<% = xCoronWidth %>%">：</td>
		        <td class="cell_right" width="<% = xCodeWidth %>%"><%=aplngTenpoCd %></td>
		        <td class="cell_left"  width="<% = xNameWidth %>%"><%=xstrTenpoNm %></td>
	            <td class="cell_left"  width="<% = xIndexWidth %>%">部門</td>
	            <td class="cell_right" width="<% = xCoronWidth %>%">：</td>
		        <td class="cell_right" width="<% = xCodeWidth %>%"><%= cfIIf(xintBumon = 0, "", xintBumon) %></td>
		        <td class="cell_left"  width="<% = xNameWidth %>%"><%= xstrBumonNm %></td>
            </tr>
            </table>

		    <%
		    'ページ遷移用hidden項目 
		    %>
		    <input type="hidden" id="hidTenpoCd"		value="<%= aplngTenpoCd %>">
		    <input type="hidden" id="hidTenpoNm"		value="<%= xstrTenpoNm %>">
		    <input type="hidden" id="hidBumonCd"		value="<%= xintBumon %>">
		    <input type="hidden" id="hidBumonNm"		value="<%= xstrBumonNm %>">
		    <input type="hidden" id="hidHaikiDate"  	value="<%= xstrHaikiDate %>">
		    <input type="hidden" id="hidHaikiTaisho"  	value="<%= xintHaikiTaisho %>">
		    <input type="hidden" id="hidInputTani"      value="<%= xintInputTani %>" />
    		<input type="hidden" id="hidHaikiWarningVal"    value="<%= xHaikiWarningVal %>" />
    		<input type="hidden" id="hidShiborikomi"    value="<%= apstrShiborikomi %>" />
    		
        </div>
        <%If xintHaikiTaisho = P_CON_HAIKI_TAISHO_SHOKUZAI Then %>
            <div id="divInfo2" class="divKensakuFrame_tgf450" style="height: auto; width: 200px; padding:10px; float:right; vertical-align:middle; text-align:center;">
                <%=xDispInputTani%>
            </div>
        <%End If %>
    </div>
<%
End Sub


Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'*              : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
	Dim xIdx
	Dim xIdx2
	Dim xIdxRiyu
	Dim xBGColor
	Dim xdecSuryo
	Dim xdecTanka
	Dim xdecKingaku
	Dim xWkDispNum
    Dim xWkRowNum
    Dim xWkRowCnt
	Dim xMaxRowCnt
	Dim xRowPosCnt
	Dim xTotalTextCnt
	Dim xHeightPx
	Dim xHaikiName
	Dim xTdBgColor
    Dim xTaniSuryo
    Dim xErrWarning
    Dim xBackDispNum
    Dim xClass_FontColor
    Dim xGyoCnt
	Dim xWidthMenuCode 
	Dim	xWidthMenuName 
	Dim	xWidthHaikiRiyu
	Dim	xWidthHaikiNum 
	Dim	xWidthTanka	   
	Dim	xWidthKingaku
    
    Dim xWidthShokuzaiCd
    Dim xWidthShokuzaiNm
    Dim xWidthChoriTani
	Dim	xWidthChoriTaniNum
	Dim	xWidthTankaTani

	xRowPosCnt = 0
	xTotalTextCnt = 0
	xHeightPx = 28
%>
	<%
	Call asCreateHtml_Meisai_Search_Header()
	%>
	<div id="idDisplayMeisai" style="width:1200px;">
    <%If xintHaikiTaisho = P_CON_HAIKI_TAISHO_MENU Then%>
		<!-- 廃棄対象：ﾒﾆｭｰ -->
        <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
            <table width="1000px" class="tbl_radius tbl_shadow tbl_border">
	    <%
			xWidthMenuCode  = "14%"
			xWidthMenuName  = "28%"
			xWidthHaikiRiyu = "28%"
			xWidthHaikiNum  = "11%"
			xWidthTanka	    = "10%"
			xWidthKingaku   = "9%"
		  Else%>
            <table width="950px" class="tbl_radius tbl_shadow tbl_border">
	    <%
			xWidthMenuCode  = "15%"
			xWidthMenuName  = "29%"
			xWidthHaikiRiyu = "23%"
			xWidthHaikiNum  = "12%"
			xWidthTanka	    = "11%"
			xWidthKingaku   = "10%"
		  End If%>
		<!-- ヘッダ部 -->
        <tr>
	        <td class="cell_header" align="center" width="<% = xWidthMenuCode %>">
		        メニューコード
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthMenuName %>">
		        メニュー名称
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthHaikiRiyu %>">
		        廃棄理由
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthHaikiNum %>">
		        廃棄数量
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthTanka %>">
		        単価
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthKingaku %>">
		        金額
	        </td>
        </tr>

		<!-- データ部 -->
		<%
		xIdx = 0
		Do 
			'表示順、行数取得
			xWkDispNum = Clng(apstrSearchResList(P_CON_COL_DISP_NO, xIdx))
            xWkRowCnt  = Clng(apstrSearchResList(P_CON_COL_ROW_COUNT, xIdx))
            
            xBGColor = "cell_field"			'-- 茶色
            if ((xWkDispNum - 1) mod aplngMeisaiDispCnt) mod 2 = 0 then
				'-- 偶数行は背景色を変更
				xBGColor = "cell_field_odd" '-- 白
			end if
			
			'行の高さを設定
			xHeightPx = 28 + 28 * (xWkRowCnt - 1)
			%>
		
            <tr>
				<!-- ﾒﾆｭｰCD -->
				<td class="<%=xBGColor%> cell_left" style="height:<%= xHeightPx %>px;">
					<%= apstrSearchResList(P_CON_COL_MENU_CD,xIdx)%>
	            </td>
				<!-- ﾒﾆｭｰ名称 -->
				<td class="<%=xBGColor%> cell_left">
					<%= apstrSearchResList(P_CON_COL_MENU_NM,xIdx)%>
	            </td>
				<!-- 廃棄理由 -->
				<td class="<%=xBGColor%> cell_right" style="padding:0px;">
                    <table style="height:100%; width:100%;">
                        <%
                        For xIdx2 = xIdx To xIdx+xWkRowCnt-1

                            xWkRowNum  = Clng(apstrSearchResList(P_CON_COL_ROW_NO,xIdx2))
                            '複数行存在する場合、背景色を変更する
                            xTdBgColor = "cell_td_odd"
                            If xBGColor = "cell_field" Then
                                If xWkRowNum mod 2 = 1 Then
                                    xTdBgColor = "cell_td"
                                End If
                            Else
                                If xWkRowNum mod 2 = 0 Then
                                    xTdBgColor = "cell_td"
                                End If
                            End If
                         %>
                            <tr height="25px">
                                <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
                                    <td width="40%" class="<%=xTdBgColor%>" style="padding-left:5px;">
                                        <%If xWkRowCnt = xWkRowNum Then%>
		                                    <img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" id="imgSubAddtion_<%= xWkDispNum %>_<%= xWkRowNum%>" name="imgSubAddtion" alt="追加" class="img_button" style="vertical-align:bottom;" onclick="afPageMove(this);">
		                                <%Else%>
		                                    &nbsp;
		                                <%End If%>
		                            </td>
                                    <td width="60%" class="<%=xTdBgColor%>" style="padding-right:5px;">
	                            <%Else%>
                                    <td width="100%" class="<%=xTdBgColor%>" style="padding-left:5px; padding-right:5px;">
	                            <%End If%>
                                    <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
    	                                <select id="selHaikiRiyuCD_<%= xWkDispNum %>_<%= xWkRowNum%>" style="width:210px;">
		                                <%
		                                For xIdxRiyu = 0 To UBound(apHaikiRiyuTbl, 2)
		                                %>
    					                    <option value="<% = apHaikiRiyuTbl(0, xIdxRiyu) %>" <% = cfCompareToSelected(apstrSearchResList(P_CON_COL_HAIKI_RIYU,xIdx2), apHaikiRiyuTbl(0, xIdxRiyu)) %>><% = apHaikiRiyuTbl(1, xIdxRiyu) %></option>
				                        <%
				                        Next
				                        %>
				                        </select>
		                            <%Else%>
		                                <%
		                                For xIdxRiyu = 0 To UBound(apHaikiRiyuTbl, 2)
    					                    If cfCompareToSelected(apstrSearchResList(P_CON_COL_HAIKI_RIYU,xIdx2), apHaikiRiyuTbl(0, xIdxRiyu)) = "selected" Then
		                                        xHaikiName = apHaikiRiyuTbl(1, xIdxRiyu)
    					                    End If
				                        Next
				                        %>
                        				<label align="left" style="margin-right:1px;width:210px;" id="selHaikiRiyuCD_<%= xWkDispNum %>_<%= xWkRowNum%>" ><% = xHaikiName %></label>
		                            <%End If%>
		                        </td>
		                    </tr>
                            <%
                         Next
                         %>
                    </table>
                    <input type="hidden" id="hidHaikiRiyuCnt" value="<%= apHaikiRiyuCnt %>" >
	            </td>
				<td class="<%=xBGColor%> cell_right" style="padding:0px;">
                    <table style="height:100%; width:100%;">
                        <%
                        '比較用表示順を退避
                        For xIdx2 = xIdx To xIdx + xWkRowCnt-1
                            xWkRowNum  = Clng(apstrSearchResList(P_CON_COL_ROW_NO,xIdx2))
				            '-- 表示変換（空白、カンマ編集）
				            xdecSuryo = apstrSearchResList(P_CON_COL_HAIKI_SURYO,xIdx2)

				            If xdecSuryo = 0 or IsNull(xdecSuryo) = true Then
					            xdecSuryo = ""
				            Else
				                If (xdecSuryo - Fix(xdecSuryo)) = 0 Then
					                xdecSuryo = cfFormatCommaNumber(Fix(CCur(xdecSuryo)),0)
				                Else
					                xdecSuryo = cfFormatCommaNumber(Fix(CCur(xdecSuryo)),0) & "." & Mid((xdecSuryo - Fix(xdecSuryo)), 3)
					            End If
				            End If

                            '複数行存在する場合、背景色を変更する
                            xTdBgColor = "cell_td_odd"
                            If xBGColor = "cell_field" Then
                                If xWkRowNum mod 2 = 1 Then
                                    xTdBgColor = "cell_td"
                                End If
                            Else
                                If xWkRowNum mod 2 = 0 Then
                                    xTdBgColor = "cell_td"
                                End If
                            End If
	                         %>
				            <!-- 廃棄数量 -->
                            <tr height="25px">
				                <td align=right class="<%=xTdBgColor%>" style="padding-left:5px; padding-right:5px;">
                                    <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
	                                    <input type="text" id="txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" class="txtSuryo_Input" maxlength="10"
					                        onblur="afHaikiSuryoChange('txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>','idKingakulbl_<%= xWkDispNum %>','hidHaikiSuryo_<%= xWkDispNum %>_<%= apstrSearchResList(P_CON_COL_ROW_NO,xIdx2) %>',<%= xWkDispNum %>)"
					                        onkeyup="if(window.event.keyCode==13){afChgTab2(<%= xTotalTextCnt + 1 %>);}"
					                        value="<%= xdecSuryo %>" name="<%=xTotalTextCnt + 1 %>">
		                            <%Else%>
                        				<label style="margin-right:1px;" id="txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" ><%= xdecSuryo %></label>
		                            <%End If%>
				                    <input type="hidden" id="hidHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" value="<%= apstrSearchResList(P_CON_COL_HAIKI_SURYO,xIdx2) %>" >
                                </td>
                            </tr>
                            <%
                            xMaxRowCnt = Clng(xWkRowCnt)                '表示順内の行数
                            xTotalTextCnt = xTotalTextCnt + 1           'テーブル内全行数
                            xRowPosCnt = xRowPosCnt + 1                 'テキストボックスのカウント
                            %>
			                <!-- テキストボックスのカウント -->
		                    <input type="hidden" id="hidRowPosCnt_<%= xWkDispNum %>_<%= xWkRowNum %>" value="<%= xRowPosCnt %>" >
                            <input type="hidden" name="hid_<%=xTotalTextCnt %>" value="<%= xTotalTextCnt %>" >
                        <%
                        Next
                         %>
			            <!-- 表示順内での行数 -->
		                <input type="hidden" id="hidMaxRowCnt_<%= xWkDispNum %>" value="<%= xMaxRowCnt %>" >
                    </table>
	            </td>

	            <%
				xdecTanka = apstrSearchResList(P_CON_COL_HAIKI_TANKA,xIdx)

				If IsNull(xdecTanka) = true Then
					xdecTanka = 0
				End If
                xdecTanka = FormatNumber(CCur(xdecTanka), 2, -1, 0, -1)
	             %>
				<!-- 単価 -->
				<td class="<%=xBGColor%> cell_right">
					<span class="txtInput_Tanka_<%= xWkDispNum %>"><%= xdecTanka %></sapn>
					<input type="hidden" id="hidInput_Tanka_<%= xWkDispNum %>" value="<%= xdecTanka %>" >
	            </td>

	            <%
				'-- 表示変換（空白、カンマ編集）
				xdecKingaku = apstrSearchResList(P_CON_COL_KINGAKU,xIdx)

				If apstrSearchResList(P_CON_COL_SURYO_SUM,xIdx) = 0 Then
                    xdecKingaku = ""
				ElseIf IsNull(xdecKingaku) = true or xdecKingaku = 0 Then
					xdecKingaku = 0
				Else
				    xdecKingaku = Round(xdecKingaku)
				    xdecKingaku = cfFormatCommaNumber(Fix(CCur(xdecKingaku)),0)
				End If
	             %>
				<!-- 金額 -->
				<td class="<%=xBGColor%> cell_right">
                    <span class="idKingakulbl_<%= xWkDispNum %>"><%= xdecKingaku %></sapn>
	            </td>
				<input type="hidden" id="idKingakulbl_<%= xWkDispNum %>" value="" >
            </tr>
		<%
		xIdx = xIdx + xWkRowCnt
		If xIdx > ubound(apstrSearchResList,2) Then
		    Exit Do
		End If
		Loop
		 %>
            
        </table>
    <%Else %>
		<!-- 廃棄対象：半製品・食材 -->
        <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
            <table class="tbl_radius tbl_shadow tbl_border">
	    <%
            xWidthShokuzaiCd = "130px"
            xWidthShokuzaiNm = "265px"
			xWidthHaikiRiyu = "275px"
            xWidthChoriTani = "65px"
			If xintInputTani = P_CON_MEISAI_TANI_CHORI Then
				xWidthChoriTaniNum = "100px"
				xWidthTankaTani    = "80px"
			Else
				xWidthChoriTaniNum = "80px"
				xWidthTankaTani    = "100px"
			End If
            xWidthTankaTani = "60px"
            xWidthTanka     = "80px"
            xWidthKingaku   = "85px"
		  Else%>
            <table width="1150px" class="tbl_radius tbl_shadow tbl_border">
	    <%
            xWidthShokuzaiCd = "130px"
            xWidthShokuzaiNm = "265px"
			xWidthHaikiRiyu = "225px"
            xWidthChoriTani = "65px"
			If xintInputTani = P_CON_MEISAI_TANI_CHORI Then
				xWidthChoriTaniNum = "100px"
				xWidthTankaTani    = "80px"
			Else
				xWidthChoriTaniNum = "80px"
				xWidthTankaTani    = "100px"
			End If
            xWidthTankaTani = "60px"
            xWidthTanka     = "80px"
            xWidthKingaku   = "85px"
		  End If%>
		<!-- ヘッダ部 -->
        <tr>
	        <td class="cell_header" align="center" width="<% = xWidthShokuzaiCd %>">
		        食材コード
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthShokuzaiNm %>">
		        食材名称【規格】
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthHaikiRiyu %>">
		        廃棄理由
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthChoriTaniNum %>">
		        調理単位数量
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthChoriTani %>">
		        調理単位
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthTankaTani %>" nowrap>
		        単価単位数量
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthTankaTani %>">
		        単価単位
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthTanka %>">
		        単価
	        </td>
	        <td class="cell_header" align="center" width="<% = xWidthKingaku %>">
		        金額
	        </td>
        </tr>
		<!-- データ部 -->
        <%If apintMeisaiAllCnt <> 0 Then
		    xIdx = 0
		    xBackDispNum = 0
		    xBGColor = "cell_field_odd" '-- 白
		    Do 
			    '表示順、行数取得
			    xWkDispNum = Clng(apstrSearchResList(P_CON_COL_DISP_NO, xIdx))
                xWkRowCnt  = Clng(apstrSearchResList(P_CON_COL_ROW_COUNT, xIdx))
                
                If xIdx <> 0 and xBackDispNum <> xWkDispNum Then
                    '前レコードと表示順が違う場合
                    If xBGColor = "cell_field" Then
                        '前表示順の背景色が茶色の場合、背景所を白へ
                        xBGColor = "cell_field_odd"     '-- 白
                    Else
                        '前表示順の背景色が白の場合、背景所を茶色へ
                        xBGColor = "cell_field"			'-- 茶色
                    End If 
                End If
                
                '比較用に表示順を退避
			    xBackDispNum = Clng(apstrSearchResList(P_CON_COL_DISP_NO, xIdx))

			    '行の高さを設定
			    xHeightPx = 28 + 28 * (xWkRowCnt - 1)
			    %>

                <tr>
				    <!-- 食材CD -->
				    <td class="<%=xBGColor%> cell_left" style="height:<%= xHeightPx %>px;">
					    <%= apstrSearchResList(P_CON_COL_SHOKUZAI_CD,xIdx)%>
	                </td>

				    <!-- 食材名称 -->
				    <td class="<%=xBGColor%> cell_left">
					    <%= apstrSearchResList(P_CON_COL_SHOKUZAI_NM,xIdx)%>
	                </td>
    	            
				    <!-- 廃棄理由 -->
				    <td class="<%=xBGColor%> cell_right" style="padding:0px;">
                        <table style="height:100%; width:100%;">
                            <%xGyoCnt = 1
                            For xIdx2 = xIdx To xIdx+xWkRowCnt-1

                                xWkRowNum  = Clng(apstrSearchResList(P_CON_COL_ROW_NO,xIdx2))
                                '複数行存在する場合、背景色を変更する
                                xTdBgColor = "cell_td_odd"
                                If xBGColor = "cell_field" Then
                                    If xGyoCnt mod 2 = 1 Then
                                        xTdBgColor = "cell_td"
                                    End If
                                Else
                                    If xGyoCnt mod 2 = 0 Then
                                        xTdBgColor = "cell_td"
                                    End If
                                End If
                             %>
                                <tr height="25px" >
                                    <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
                                        <td width="40%" class="<%=xTdBgColor%>" style="padding-left:5px;">
                                            <%If xWkRowCnt = xWkRowNum and apstrShiborikomi <> "W" Then%>
		                                        <img src="<%= G_CON_IMG_BTN_SUB_ADDTION %>" id="imgSubAddtion_<%= xWkDispNum %>_<%= xWkRowNum%>" name="imgSubAddtion" alt="追加" class="img_button" style="vertical-align:bottom;" onclick="afPageMove(this);">
		                                    <%Else%>
		                                        &nbsp;
		                                    <%End If%>
		                                </td>
                                        <td width="60%" class="<%=xTdBgColor%>" style="padding-left:5px; padding-right:2px;">
	                                <%Else%>
                                        <td width="100%" class="<%=xTdBgColor%>" style="padding-left:5px; padding-right:5px;">
	                                <%End If%>
                                        <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
	    	                                <select id="selHaikiRiyuCD_<%= xWkDispNum %>_<%= xWkRowNum%>" style="width:210px;">
		                                    <%
		                                    For xIdxRiyu = 0 To UBound(apHaikiRiyuTbl, 2)
		                                    %>
    					                        <option value="<% = apHaikiRiyuTbl(0, xIdxRiyu) %>" <% = cfCompareToSelected(apstrSearchResList(P_CON_COL_HAIKI_RIYU,xIdx2), apHaikiRiyuTbl(0, xIdxRiyu)) %>><% = apHaikiRiyuTbl(1, xIdxRiyu) %></option>
				                            <%
				                            Next
				                            %>
				                            </select>
		                                <%Else%>
		                                    <%
		                                    For xIdxRiyu = 0 To UBound(apHaikiRiyuTbl, 2)
		                                        If cfCompareToSelected(apstrSearchResList(P_CON_COL_HAIKI_RIYU,xIdx2), apHaikiRiyuTbl(0, xIdxRiyu)) = "selected" Then
		                                            xHaikiName = apHaikiRiyuTbl(1, xIdxRiyu)
		                                        End If
				                            Next
				                            %>
                        				    <label align="left" style="margin-right:1px;width:210px;" id="selHaikiRiyuCD_<%= xWkDispNum %>_<%= xWkRowNum%>" ><% = xHaikiName %></label>
		                                <%End If%>
		                            </td>
		                        </tr>
                                <%xGyoCnt = xGyoCnt + 1
                             Next
                             %>
                        </table>
                        <input type="hidden" id="hidHaikiRiyuCnt" value="<%= apHaikiRiyuCnt %>" >
	                </td>
                    <%If xintInputTani = P_CON_MEISAI_TANI_TANKA Then%>
<!--S.単価単位の場合-->
				        <!-- 調理単位数量 -->
				        <td class="<%=xBGColor%> cell_right"  style="padding:0px;">
                            <table style="height:100%; width:100%;">
                                <%xGyoCnt = 1
                                '比較用表示順を退避
                                For xIdx2 = xIdx To xIdx + xWkRowCnt - 1
                                    xWkRowNum  = Clng(apstrSearchResList(P_CON_COL_ROW_NO,xIdx2))
        				            
				                    '-- 表示変換（空白、カンマ編集）
				                    xdecSuryo = apstrSearchResList(P_CON_COL_HAIKI_SURYO,xIdx2)
				                    If xdecSuryo = 0 or IsNull(xdecSuryo) = true Then
					                    xTaniSuryo = ""
				                    Else
                                        '単価単位時、廃棄数量が入力されていれば小数点第3位を四捨五入
                                        xTaniSuryo = CDbl(xdecSuryo) * CDbl(apstrSearchResList(P_CON_COL_CHORI_BAIRITU,xIdx))
                                        xTaniSuryo = FormatNumber(xTaniSuryo, 2, -1, 0, -1)
                                        If xTaniSuryo = 0.00 Then
                                            xTaniSuryo = ""
                                        Else
				                            If (xTaniSuryo - Fix(xTaniSuryo)) = 0 Then
					                            xTaniSuryo = cfFormatCommaNumber(Fix(CCur(xTaniSuryo)),0)
				                            Else
					                            xTaniSuryo = CDbl(cfFormatCommaNumber(Fix(CCur(xTaniSuryo)),0) & "." & Mid(xTaniSuryo, InStr(xTaniSuryo,".") + 1))
					                        End If
                                        End If
                                    End If
                                    
                                    '複数行存在する場合、背景色を変更する
                                    xTdBgColor = "cell_td_odd"
                                    If xBGColor = "cell_field" Then
                                        If xGyoCnt mod 2 = 1 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    Else
                                        If xGyoCnt mod 2 = 0 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    End If
	                                 %>
				                    <tr height="25px">
				                        <td align=right class="<%=xTdBgColor%>" id="idtxtTaniSuryo_<%= xWkDispNum%>_<%=xWkRowNum %>" style="width:83%; padding-right:5px;">
				                            <%=xTaniSuryo %>
				                        </td>
				                    </tr>
                                <%xGyoCnt = xGyoCnt + 1
                                Next
                                 %>
				            </table>
	                    </td>
				        <!-- 調理単位 -->
				        <td class="<%=xBGColor%> cell_center">
		                    <%=apstrSearchResList(P_CON_COL_CHORI_TANI,xIdx) %>
	                    </td>
				        <td class="<%=xBGColor%> cell_right" style="padding:0px;">
                            <table style="height:100%; width:100%;">
                                <%xGyoCnt = 1
                                '比較用表示順を退避
                                For xIdx2 = xIdx To xIdx + xWkRowCnt - 1
                                    xErrWarning = ""
                                    xWkRowNum  = Clng(apstrSearchResList(P_CON_COL_ROW_NO,xIdx2))
    				                
				                    '-- 表示変換（空白、カンマ編集）
				                    xdecSuryo = apstrSearchResList(P_CON_COL_HAIKI_SURYO,xIdx2)

				                    xClass_FontColor = ""
				                    If xdecSuryo = 0 or IsNull(xdecSuryo) = true Then
					                    xdecSuryo = ""
				                    Else
                                        '単価単位時、廃棄数量が入力されていれば小数点第3位を四捨五入
                                        xTaniSuryo = CDbl(xdecSuryo) * CDbl(apstrSearchResList(P_CON_COL_CHORI_BAIRITU,xIdx))
                                        xTaniSuryo = FormatNumber(xTaniSuryo, 2, -1, 0, -1)
                                        If xHaikiWarningVal <> 9999999 and CDbl(xdecSuryo) * CDbl(apstrSearchResList(P_CON_COL_HAIKI_TANKA,xIdx)) > xHaikiWarningVal Then
                                            xErrWarning = "W"
                                            xClass_FontColor = "ErrWarning_font_Blue"
                                        End If

				                        If (xdecSuryo - Fix(xdecSuryo)) = 0 Then
				                            '廃棄数量が整数の場合
					                        xdecSuryo = cfFormatCommaNumber(Fix(CCur(xdecSuryo)),0)
				                        Else
				                            '廃棄数量が小数の場合、小数第3位まで表示
					                        xdecSuryo = CDbl(cfFormatCommaNumber(Fix(CCur(xdecSuryo)),0) & "." & Mid(xdecSuryo, InStr(xdecSuryo,".") + 1))
					                    End If
				                    End If

                                    '複数行存在する場合、背景色を変更する
                                    xTdBgColor = "cell_td_odd"
                                    If xBGColor = "cell_field" Then
                                        If xGyoCnt mod 2 = 1 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    Else
                                        If xGyoCnt mod 2 = 0 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    End If
	                                 %>
				                    <!-- 廃棄数量 -->
				                    <tr height="25px">
				                        <td align=right class="<%=xTdBgColor%>" style="width:83%; padding-left:5px;">
                                            <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
	                                            <input type="text" id="txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" class="txtSuryo_Input" maxlength="10"
					                                onblur="afHaikiSuryoChange('txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>','idKingakulbl_<%= xWkDispNum %>','hidHaikiSuryo_<%= xWkDispNum %>_<%= apstrSearchResList(P_CON_COL_ROW_NO,xIdx2) %>',<%= xWkDispNum %>,<%= apstrSearchResList(P_CON_COL_ROW_NO,xIdx2) %>)"
					                                onkeyup="if(window.event.keyCode==13){afChgTab2(<%= xTotalTextCnt + 1 %>);}"
					                                value="<%= xdecSuryo %>"  name="<%=xTotalTextCnt + 1 %>">
		                                    <%Else%>
                        				        <label style="margin-right:1px;" id="txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" ><%= xdecSuryo %></label>
		                                    <%End If%>
				                            <input type="hidden" id="hidHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" value="<%= apstrSearchResList(P_CON_COL_HAIKI_SURYO,xIdx2) %>" >
                                        </td>
				                        <td align=right class="<%=xTdBgColor%>" style="width:17%;padding-right:5px;">
		                                    <span id="idtxtErr_Warning_<%= xWkDispNum %>_<%= xWkRowNum %>" class="<%=xClass_FontColor %>"><%=xErrWarning %></span>
                                        </td>
                                    </tr>
                                    <%
                                    xMaxRowCnt = Clng(xWkRowCnt)                '表示順内の行数
                                    xTotalTextCnt = xTotalTextCnt + 1           'テーブル内全行数
                                    xRowPosCnt = xRowPosCnt + 1                 'テキストボックスのカウント
                                    %>
			                        <!-- テキストボックスのカウント -->
		                            <input type="hidden" id="hidRowPosCnt_<%= xWkDispNum %>_<%= xWkRowNum %>" value="<%= xRowPosCnt %>" >
		                            <input type="hidden" name="hid_<%=xTotalTextCnt %>" value="<%= xTotalTextCnt %>" >
                                <%xGyoCnt = xGyoCnt + 1
                                Next
                                 %>
			                    <!-- 表示順内での行数 -->
		                        <input type="hidden" id="hidMaxRowCnt_<%= xWkDispNum %>" value="<%= xMaxRowCnt %>" >
                            </table>
	                    </td>
<!--E.単価単位の場合-->
	                <%Else %>
<!--S.調理単位の場合-->
				        <td class="<%=xBGColor%> cell_right" style="padding:0px;">
                            <table style="height:100%; width:100%;">
                                <%xGyoCnt = 1
                                '比較用表示順を退避
                                For xIdx2 = xIdx To xIdx + xWkRowCnt-1
                                    xErrWarning = ""
                                    xWkRowNum  = Clng(apstrSearchResList(P_CON_COL_ROW_NO,xIdx2))
				                    '-- 表示変換（空白、カンマ編集）
				                    xdecSuryo = apstrSearchResList(P_CON_COL_HAIKI_SURYO,xIdx2)
				                    
				                    xClass_FontColor = ""
				                    If xdecSuryo = 0 or IsNull(xdecSuryo) = true Then
					                    xTaniSuryo = ""
				                    Else
                                        '単価単位時、廃棄数量が入力されていれば小数点第2位を四捨五入
                                        xTaniSuryo = CDbl(xdecSuryo) * CDbl(apstrSearchResList(P_CON_COL_CHORI_BAIRITU,xIdx))
                                        xTaniSuryo = FormatNumber(xTaniSuryo, 2, -1, 0, -1)

			                            If (xTaniSuryo - Fix(xTaniSuryo)) = 0 Then
				                            xTaniSuryo = cfFormatCommaNumber(Fix(CCur(xTaniSuryo)),0)
			                            Else
				                            xTaniSuryo = CDbl(cfFormatCommaNumber(Fix(CCur(xTaniSuryo)),0) & "." & Mid(xTaniSuryo, InStr(xTaniSuryo,".") + 1))
				                        End If
					                    
                                        If xHaikiWarningVal <> 9999999 and CDbl(xdecSuryo) * CDbl(apstrSearchResList(P_CON_COL_HAIKI_TANKA,xIdx)) > xHaikiWarningVal Then
                                            xErrWarning = "W"
                                            xClass_FontColor = "ErrWarning_font_Blue"
                                        End If
				                    End If

                                    '複数行存在する場合、背景色を変更する
                                    xTdBgColor = "cell_td_odd"
                                    If xBGColor = "cell_field" Then
                                        If xGyoCnt mod 2 = 1 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    Else
                                        If xGyoCnt mod 2 = 0 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    End If
	                                %>
				                    <!-- 廃棄数量 -->
				                    <tr height="25px">
				                        <td align=right class="<%=xTdBgColor%>" style="width:83%; padding-left:5px;">
                                            <%If apintZaikoKanriFlg = P_CON_ZAIKO_KANRI_IN Then%>
	                                            <input type="text" id="txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" class="txtSuryo_Input" maxlength="10"
					                                onblur="afHaikiSuryoChangeCyori('txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>','idKingakulbl_<%= xWkDispNum %>','hidHaikiSuryo_<%= xWkDispNum %>_<%= apstrSearchResList(P_CON_COL_ROW_NO,xIdx2) %>',<%= xWkDispNum %>,<%= apstrSearchResList(P_CON_COL_ROW_NO,xIdx2) %>)"
					                                onkeyup="if(window.event.keyCode==13){afChgTab2(<%= xTotalTextCnt + 1 %>);}"
					                                value="<%= xTaniSuryo %>" name="<%=xTotalTextCnt + 1 %>">
		                                    <%Else%>
		                                        <label style="margin-right:1px;" id="txtHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" ><%= xTaniSuryo %></label>
		                                    <%End If%>
				                            <input type="hidden" id="hidHaikiSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" value="<%= xTaniSuryo %>" >
				                            <input type="hidden" id="hidCheckSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" value="" >
                                        </td>
				                        <td align=right class="<%=xTdBgColor%>" style="width:17%;padding-right:5px;">
		                                    <span id="idtxtErr_Warning_<%= xWkDispNum %>_<%= xWkRowNum %>" class="<%=xClass_FontColor %>" onclick="asCheckErrorSuryo_Link(this);"><%=xErrWarning %></span>
                                        </td>
	                                </tr>
                                    <%
                                    xMaxRowCnt = Clng(xWkRowCnt)                '表示順内の行数
                                    xTotalTextCnt = xTotalTextCnt + 1           'テーブル内全行数
                                    xRowPosCnt = xRowPosCnt + 1                 'テキストボックスのカウント
                                    %>
			                        <!-- テキストボックスのカウント -->
		                            <input type="hidden" id="hidRowPosCnt_<%= xWkDispNum %>_<%= xWkRowNum %>" value="<%= xRowPosCnt %>" >
		                            <input type="hidden" name="hid_<%=xTotalTextCnt %>" value="<%= xTotalTextCnt %>" >
                                <%xGyoCnt = xGyoCnt + 1
                                Next
                                %>
			                    <!-- 表示順内での行数 -->
		                        <input type="hidden" id="hidMaxRowCnt_<%= xWkDispNum %>" value="<%= xMaxRowCnt %>" >
                            </table>
                        </td>
				        <!-- 調理単位 -->
				        <td class="<%=xBGColor%> cell_center">
		                    <%=apstrSearchResList(P_CON_COL_CHORI_TANI,xIdx) %>
	                    </td>
				        <!-- 単価単位数量 -->
				        <td class="<%=xBGColor%> cell_right"  style="padding:0px;">
                            <table style="height:100%; width:100%;">
                                <%xGyoCnt = 1
                                '比較用表示順を退避
                                For xIdx2 = xIdx To xIdx + xWkRowCnt-1
                                    xWkRowNum  = Clng(apstrSearchResList(P_CON_COL_ROW_NO,xIdx2))
        				            
				                    '-- 表示変換（空白、カンマ編集）
				                    xdecSuryo = apstrSearchResList(P_CON_COL_HAIKI_SURYO,xIdx2)
				                    If xdecSuryo = 0 or IsNull(xdecSuryo) = true Then
					                    xdecSuryo = ""
					                Else
					                    xdecSuryo = FormatNumber(xdecSuryo, 3, -1, 0, -1)
			                            If (xdecSuryo - Fix(xdecSuryo)) = 0 Then
				                            xdecSuryo = cfFormatCommaNumber(Fix(CCur(xdecSuryo)),0)
			                            Else
				                            xdecSuryo = CDbl(cfFormatCommaNumber(Fix(CCur(xdecSuryo)),0) & "." & Mid(xdecSuryo, InStr(xdecSuryo,".") + 1))
				                        End If
                                    End If
                                    
                                    '複数行存在する場合、背景色を変更する
                                    xTdBgColor = "cell_td_odd"
                                    If xBGColor = "cell_field" Then
                                        If xGyoCnt mod 2 = 1 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    Else
                                        If xGyoCnt mod 2 = 0 Then
                                            xTdBgColor = "cell_td"
                                        End If
                                    End If
	                                 %>
				                    <tr height="25px">
				                        <td align=right class="<%=xTdBgColor%>" id="idtxtTaniSuryo_<%= xWkDispNum %>_<%= xWkRowNum %>" style="width:83%; padding-right:5px;">
				                            <%=xdecSuryo %>
				                        </td>
				                    </tr>
                                <%xGyoCnt = xGyoCnt + 1
                                Next
                                 %>
				            </table>
	                    </td>
<!--E.調理単位の場合-->
	                <%End If %>
				    <!-- 単価単位 -->
				    <td class="<%=xBGColor%> cell_center">
		                <%=apstrSearchResList(P_CON_COL_TANI,xIdx) %>
	                </td>
	                <%
				    xdecTanka = apstrSearchResList(P_CON_COL_HAIKI_TANKA,xIdx)

				    If IsNull(xdecTanka) = true Then
					    xdecTanka = 0
				    End If
                    xdecTanka = FormatNumber(CCur(xdecTanka), 2, -1, 0, -1)
	                 %>
				    <!-- 単価 -->
				    <td class="<%=xBGColor%> cell_right">
					    <span class="txtInput_Tanka_<%= xWkDispNum %>"><%= xdecTanka %></sapn>
					    <input type="hidden" id="hidInput_Tanka_<%= xWkDispNum %>" value="<%= xdecTanka %>" >
	                </td>
	                <%
				    '-- 表示変換（空白、カンマ編集）
				    xdecKingaku = apstrSearchResList(P_CON_COL_KINGAKU,xIdx)

				    If apstrSearchResList(P_CON_COL_SURYO_SUM,xIdx) = 0 Then
                        xdecKingaku = ""
				    ElseIf IsNull(xdecKingaku) = true or xdecKingaku = 0 Then
					    xdecKingaku = 0
				    Else
				        xdecKingaku = Round(xdecKingaku)
				        xdecKingaku = cfFormatCommaNumber(Fix(CCur(xdecKingaku)),0)
				    End If
	                 %>
				    <!-- 金額 -->
				    <td class="<%=xBGColor%> cell_right">
                        <span class="idKingakulbl_<%= xWkDispNum %>"><%= xdecKingaku %></label>
	                </td>
				    <input type="hidden" id="idKingakulbl_<%= xWkDispNum %>" value="" >
                    <input type="hidden" id="hidCyoriBairitu_<%= xWkDispNum %>" value="<%= apstrSearchResList(P_CON_COL_CHORI_BAIRITU,xIdx) %>" />
                </tr>
		    <%
		    xIdx = xIdx + xWkRowCnt
		    If xIdx > ubound(apstrSearchResList,2) Then
		        Exit Do
		    End If
		    Loop%>
		<input type="hidden" id="hidMinDispCnt"  	    value="<%= apstrSearchResList(P_CON_COL_DISP_NO, 0) %>">
        <%End If %>
        </table>
    <%End If %>
    
		<%'更新処理用hidden項目 %>
		<input type="hidden" id="hidKessanDay"				value="<%= apintKessanDay %>" />
		<input type="hidden" id="hidGatsudoFlg"				value="<%= apintGatsudoFlg %>" />
		<input type="hidden" id="hidZaikoShimeYM"			value="<%= apstrZaikoShimeYM %>" />
		<input type="hidden" id="hidZaikoKanri"				value="<%= apintZaikoKanriFlg %>" />
		<input type="hidden" id="hidTotalTextCnt"		    value="<%= xTotalTextCnt %>">
		<input type="hidden" id="hidHaikiRiyuInit"			value="<%= aplngHaikiRiyuInit %>">
		<input type="hidden" id="hidZaikoShimeJyokyoYM"  	value="<%= apstrZaikoShimeJyokyoYM  %>">
		<input type="hidden" id="hidZaikoShimeJyokyoStatus"	value="<%= apstrZaikoShimeJyokyoStatus  %>">
	</div>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xVisiblePageMove    'ページ遷移関連表示スタイル
		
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
    <br />
	<div id="divPageButtons">

	    <%If xintHaikiTaisho = P_CON_HAIKI_TAISHO_SHOKUZAI Then %>
		    <!--廃棄対象：食材・半製品-->
		    <table style="width:1200px;">
		    <tr>
			    <td class="cell_left" width="50%">
				    <table style="height:23px;width:100%;">
				    <tr>
				        <td width="7%">
                            <img class="img_center img_button" name="imgError" id="imgAll" alt="全て" src="<%= P_CON_IMG_BTN_ALL %>" onclick="afPageMove(this);">
				        </td>
				        <td class="cell_left" style="color:Red; font-weight:bold;" width="16%">
				            &nbsp;：全件表示
				        </td>
				        <td width="7%">
                            <img class="img_center img_button" name="imgError" id="imgError" alt="エラー" src="<%= P_CON_IMG_BTN_ERROR %>" onclick="asCheckErrorSuryo_Button();">
				        </td>
				        <td class="cell_left" style="color:Red; font-weight:bold;" width="38%">
				            &nbsp;：調理単位数量÷調理倍率と<br>単価単位数量が一致しないﾃﾞｰﾀ
				        </td>
				        <td width="7%">
                            <img class="img_center img_button" name="imgWarning" id="imgWarning" alt="警告"   src="<%= P_CON_IMG_BTN_WARNING %>" onclick="afPageMove(this);">
				        </td>
				        <td class="cell_left" style="color:Blue; font-weight:bold;" width="25%">
				            &nbsp;：想定金額超過ﾃﾞｰﾀ
				        </td>
				    </tr>
				    </table>
			    </td>
		<%Else%>
		    <!--廃棄対象：メニュー-->
		    <table style="width:1000px;">
		    <tr>
		<%End If%>
        <%If apintMeisaiAllCnt = 0 Then
			xVisiblePageMove = "hidden;"
        Else
			xVisiblePageMove = "visible;"
        End If%>
			<td class="cell_right" style="visibility:<%=xVisiblePageMove%>">
				<table>
				<tr>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="afPageMove(this);" />
					</td class="cell_center">
					<td width="10%">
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
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="afPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>
			<td class="cell_right" style="visibility:<%=xVisiblePageMove%>" width="30%">
				表示件数
				<select id="selMeisaiDispCnt" class="selNum3" onchange="afPageMove(this);" onfocus="afGetDispCnt(this.value);">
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
		<input type="hidden" id="hidPageMax"			value="<%= xPageMax %>">
		<input type="hidden" id="hidMeisaiAllCnt"	value="<%= apintMeisaiAllCnt %>">

	</div>
<%
End Sub
%>

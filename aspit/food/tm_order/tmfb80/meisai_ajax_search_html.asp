<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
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
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xstrDispKikan

	xstrDispKikan = apCalDateArray(0, 0) & "年" & afGetKeta(apCalDateArray(1, 0), 2) & "月" & afGetKeta(apCalDateArray(2, 0), 2) & "日(" & apWeekDayName(apCalDateArray(3, 0)) & ") ～ "
	xstrDispKikan = xstrDispKikan & apCalDateArray(0, P_CON_CAL_DAYS_COUNT) & "年" & afGetKeta(apCalDateArray(1, P_CON_CAL_DAYS_COUNT), 2) & "月" & afGetKeta(apCalDateArray(2, P_CON_CAL_DAYS_COUNT), 2) & "日(" & apWeekDayName(apCalDateArray(3, P_CON_CAL_DAYS_COUNT)) & ")"

	%>
	
    <div id="divInfo" name="divInfo" class="divKensakuFrame" style="height:auto; width:800px; padding:10px;">
        <table width="100%">
        <colgroup>
			<col width="10%" />
			<col width="2%" />
			<col width="34%" />
			<col width="12%" />
			<col width="2%" />
			<col width="40%" />
        </colgroup>
        <tr>
	        <td class="cell_left">対象期間</td>
	        <td class="cell_left">：</td>
		    <td class="cell_left" colspan="4"><%= xstrDispKikan%></td>
        </tr>
        <tr>
	        <td class="cell_left">配送部門名</td>
	        <td class="cell_left">：</td>
		    <td class="cell_left"><%= apStrHaisoBumonName %></td>
	        <td class="cell_left">店舗名</td>
	        <td class="cell_left">：</td>
		    <td class="cell_left"><%= xstrArrTenpo(0) %><%= xstrOtherTenpo%></td>
        </tr>
        <tr>
	        <td class="cell_left">地区名</td>
	        <td class="cell_left">：</td>
		    <td class="cell_left"><%= xstrArrChiku(0) %><%= xstrOtherChiku%></td>
	        <td class="cell_left">配送パターン名</td>
	        <td class="cell_left">：</td>
		    <td class="cell_left"><%= apStrHaisoPatternName %></td>
        </tr>
        </table>

		<%'ページ遷移用hidden項目%>
		<input type="hidden" id="hidHaisoBumonIdx"		value="<%= apIntHaisoBumonIdx %>">
		<input type="hidden" id="hidHaisoBumonCD"		value="<%= apIntHaisoBumonCD %>">
		<input type="hidden" id="hidHaisoBumonName"		value="<%= apStrHaisoBumonName %>">
		<input type="hidden" id="hidChikuCD"		    value="<%= apstrChikuCD %>">
		<input type="hidden" id="hidChikuName"		    value="<%= apStrChikuName %>">
		<input type="hidden" id="hidTenpoIdx"		    value="<%= apstrTenpoIdx %>">
		<input type="hidden" id="hidTenpoCD"		    value="<%= apstrTenpoCD %>">
		<input type="hidden" id="hidTenpoName"		    value="<%= apStrTenpoName %>">
		<input type="hidden" id="hidHaisoPatternCD"		value="<%= apIntHaisoPatternCD %>">
		<input type="hidden" id="hidHaisoPatternName"   value="<%= apStrHaisoPatternName %>">
		
    </div>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xIdx
	Dim xWriteDate
	Dim xCalDateID
	Dim xIdxHD
	Dim xBGColor
	Dim xBGColorHD
	
	Dim xIdxTmp
    Dim xRowSpan
	Dim xColSpan
	Dim xYobiCnt
	Dim xVisibleBtn         'ボタン表示スタイル
	Dim xTopFlg
	Dim xShimejikan
	
	Dim xstrOldChikuCD
	Dim xstrOldTenpoCD
	Dim xstrOldNohinbi
	Dim xstrOldHaisoPatternCD
	
	Dim xstrChikuName
	Dim xstrSetteiKbn
	Dim xstrSetteiKbnClass
	Dim xstrNohinbi
	Dim xstrHacchubi
	Dim xstrShimejikan
	Dim xstrHikakuDate
	
	Dim xintSetteiKbn
	Dim xintHyojiKbn
	
	Dim xDispChikuName
	Dim xDispTenpoName
	Dim xDispTenpoCode

%>

    <div style="margin-top:10px;margin-bottom:10px;">
    <table style="width:480px;">
        <tr>
            <td colspan="2">
                【カレンダー内の情報説明】
            </td>
        </tr>
        <tr>
            <td  style="width:120px;" class="calSetClassQ">
                休日設定あり
            </td>
            <td style="width:360px;  padding-left:5px;">
                ： <span class="RinjiHoliday">臨時に休日設定</span>している場合に表示されます。
            </td>
        </tr>
        <tr>
            <td  style="width:120px;" class="calSetClassH">
                配送設定あり
            </td>
            <td style="width:360px;  padding-left:5px;">
                ： <span class="RinjiHaiso">臨時に配送可能に設定</span>している場合に表示されます。
            </td>
        </tr>
        <tr>
            <td  style="width:120px;" class="calSetClassS">
                締時間設定あり
            </td>
            <td style="width:360px;  padding-left:5px;">
                ： <span class="RinjiShimejikan">締時間のみ変更</span>している場合に表示されます。
            </td>
        </tr>
        <tr>
            <td  style="width:120px;" class="cell_cal_field_red">
                &nbsp;
            </td>
            <td style="width:360px;  padding-left:5px;">
                ： <span class="PublicHoliday">祝日</span>は背景色が日曜と同等の色になります。
            </td>
        </tr>
    </table>
    </div>

	<%
	Call asCreateHtml_Meisai_Search_Header()
	%>
<form id="frmMeisai" name="frmMeisai">

	<div id="idDispCalender">

    <table width="840px" class="tbl_radius tbl_shadow tbl_border">
    <colgroup>
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
        <col width="120px" />
    </colgroup>

	<!-- カレンダーヘッダ部 -->
    <tr>
        <td align="center" class="cell_header_Sun calTDClass">日</td>
        <td align="center" class="cell_header_tm calTDClass">月</td>
        <td align="center" class="cell_header_tm calTDClass">火</td>
        <td align="center" class="cell_header_tm calTDClass">水</td>
        <td align="center" class="cell_header_tm calTDClass">木</td>
        <td align="center" class="cell_header_tm calTDClass">金</td>
        <td align="center" class="cell_header_Sat calTDClass">土</td>
    </tr>
	<!-- カレンダー日付部 -->
    <% For xIdx = 0 to UBOUND(apCalDateArray, 2)
        'カレンダー出力用日付を取得する
        If Cint(apCalDateArray(2, xIdx)) = 1 Or xIdx = 0 Then
            'カレンダー先頭日 or 1日の場合は"MM/DD"表示
            xWriteDate = apCalDateArray(1, xIdx) & "/" & apCalDateArray(2, xIdx)
        Else
            '上記以外は"DD"表記
            xWriteDate = apCalDateArray(2, xIdx)
        End If
        
        ''年を取得
        xCalDateID = apCalDateArray(0, xIdx)
        
        ''月を2桁で取得
        If Len(apCalDateArray(1, xIdx)) = 1 Then
            xCalDateID = xCalDateID & "0" & apCalDateArray(1, xIdx)      ''例 201409
        Else
            xCalDateID = xCalDateID & apCalDateArray(1, xIdx)            ''例 201410
        End If

        ''日を2桁で取得
        If Len(apCalDateArray(2, xIdx)) = 1 Then
            xCalDateID = xCalDateID &  "0" & apCalDateArray(2, xIdx)      ''例 20140901
        Else
            xCalDateID = xCalDateID &  apCalDateArray(2, xIdx)            ''例 20141015
        End If

        '祝日設定(背景色変更)
        If apListHoliDayCnt <> 0 Then
            For xIdxHD = 0 To UBOUND(apListHoliDayTbl, 2)
                If CDate(apCalDateArray(4, xIdx)) = Cdate(apListHoliDayTbl(0, xIdxHD)) Then
                    '祝祭日を一致する場合は背景色を赤
                    xBGColorHD = "cell_cal_field_red"
                    Exit For
                Else
                    xBGColorHD = ""
                End If
            Next
        Else
            '祝祭日がない場合
            xBGColorHD = ""
        End If

        'カレンダーに日付を出力する
        Select Case (apCalDateArray(3, xIdx) + 7) Mod 7
        Case 1  '日曜日
            xBGColor = "cell_cal_field_red"%>
            <!--行開始-->
            <tr>
    <%  Case 2, 3, 4, 5, 6  '月～金曜日
            xBGColor = "cell_cal_field_paleblue"
        
        Case 0  '土曜日
            xBGColor = "cell_cal_field_blue"
        
        End Select
        %>
            
        <td class="<%=xBGColor & " " & xBGColorHD %> calTDClass" name="Setting" id="calDateId<%=xCalDateID%>">
    <%  If CDate(apstrSysDate) > CDate(apCalDateArray(4, xIdx)) Then
             'システム日付より前の場合はテキスト表示%>
            <label style="padding:0px 0px 0px 5px;"><%=xWriteDate%></label>
    <%  Else
            'システム日付以降の場合はリンク表示%>
            <a href="javascript:void(0)" onclick="asOpenPopupInsertLayer('<%=xCalDateID %>', -1);" style="color:Blue; padding:0px 0px 0px 5px;" id="calLinkID<%=xCalDateID%>"><%=xWriteDate%></a>
    <%  End If %>

            <table style="width:100%;">
                <tr>
                    <td size="2" id="calSetID<%=xCalDateID%>-1" class="">&nbsp;</td>
                </tr>
                <tr>
                    <td size="2" id="calSetID<%=xCalDateID%>-9" class="">&nbsp;</td>
                </tr>
                <tr>
                    <td size="2" id="calSetID<%=xCalDateID%>-0" class="">&nbsp;</td>
                </tr>
                
            </table>
            <input type="hidden" aspitignore="true" id="calSetID<%=xCalDateID%>-year" value="<%=apCalDateArray(0,xIdx)%>" />
            <input type="hidden" aspitignore="true" id="calSetID<%=xCalDateID%>-month" value="<%=apCalDateArray(1,xIdx)%>" />
            <input type="hidden" aspitignore="true" id="calSetID<%=xCalDateID%>-day" value="<%=apCalDateArray(2,xIdx)%>" />
        </td>

    <%  If (apCalDateArray(3, xIdx) + 7) Mod 7 = 7 Then
            '土曜日 %>
            <!--行終了-->
            </tr>
    <%  End If %>
    <%Next %>
    </table>

    <!--カレンダ内の休日区分設定用hidden-->
    <%If apListCnt > 0 Then %>
        <%For xIdx = 0 To UBound(apListTbl, 2)%>
            <!--Value値は"YYYY/MM/DD" + "YYYY/MM/DD" + "X"(納品日+発注日+休日区分を接続文字なしで結合)-->
            <input type="hidden" id="idCalDispKbn_<%=xIdx %>"  value="<%=apListTbl(P_CON_COL_NOHINBI, xIdx) & apListTbl(P_CON_COL_HACCHUBI, xIdx) & apListTbl(P_CON_COL_KYUJITU_KBN, xIdx) %>" />
            <%If ISNULL(apListTbl(P_CON_COL_SHIMEJIKAN, xIdx)) = True Then 
                xShimejikan = "99:99"
            Else    
                xShimejikan = apListTbl(P_CON_COL_SHIMEJIKAN, xIdx)
            End If %>
            <input type="hidden" id="idCalDispShimejikan_<%=xIdx %>"  value="<%=xShimejikan%>" />
            <!--配送のみを表示するための比較用hidden(地区CD+店舗CD+納品日+配送ﾊﾟﾀｰﾝCD)-->
            <input type="hidden" id="idHikakuValue_<%=xIdx %>"  value="<%=apListTbl(P_CON_COL_CHIKU_CD, xIdx) & apListTbl(P_CON_COL_TENPO_CD, xIdx) & apListTbl(P_CON_COL_NOHINBI, xIdx) & apListTbl(P_CON_COL_HAISO_PATTERN_CD, xIdx)%>" />
        <%Next %>
    <%End If %>
    <input type="hidden" id="idListCnt"   value="<%=apListCnt %>" />
    </div>

    <%'色設定紹介画面 %>
	<table style="margin-top:10px; margin-bottom:5px;">
    <colgroup>
	    <col width="340px" />
        <col width="70px" />
        <col width="15px" />
        <col width="15px" align="right" />
        <col width="60px" />
        <col width="15px" />
        <col width="15px" align="right" />
        <col width="60px" />
    </colgroup>
        <tr>
	        <td>お客様にて設定済みの臨時の配送・締時間設定の一覧&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>
	        <td align="center">【背景色】</td> 
	        <td style="outline-color:Black; height:15px;" class="cell_field_tm_orange">&nbsp;</td>
	        <td align="center">：</td>
	        <td>地区</td>
	        <td style=" outline-color:Black; height:15px;" class="cell_field_Light_Yellow">&nbsp;</td>
	        <td align="center">：</td>
	        <td>店舗</td>
	    </tr>
    </table>
</form>

<div id="idDispSetting">
    <%If apListCnt > 0 Then 'データが取得できたとき%>
        <table style="width:840px;">
        <colgroup>
            <col width="20px"/>
            <col width="70px"/>
            <col width="50px"/>
            <col width="210px"/>
            <col width="90px"/>
            <col width="95px"/>
            <col width="95px"/>
            <col width="80px"/>
            <col width="130px"/>
        </colgroup>
            <tr>
                <td class="cell_header_tm2 cell_center" colspan="2">設定</td>
                <td class="cell_header_tm2 cell_center">コード</td>
                <td class="cell_header_tm2 cell_center">名称</td>
                <td class="cell_header_tm2 cell_center">設定区分</td>
                <td class="cell_header_tm2 cell_center">日付（納品日）</td>
                <td class="cell_header_tm2 cell_center">発注日</td>
                <td class="cell_header_tm2 cell_center">締時間</td>
                <td class="cell_header_tm2 cell_center">配送パターン名</td>
            </tr>
            
            <%
            '比較用変数初期化
            xstrOldChikuCD = "99999"
            xstrOldTenpoCD = "99999"
            xstrOldNohinbi = "0000/00/00"
            xstrOldHaisoPatternCD = "99999"
            
            For xIdx = 0 To UBound(apListTbl, 2)
            
                If xstrOldChikuCD = CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) And _
                   xstrOldTenpoCD = CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) And _
                   xstrOldNohinbi = CStr(apListTbl(P_CON_COL_NOHINBI, xIdx)) And _
                   xstrOldHaisoPatternCD = CStr(apListTbl(P_CON_COL_HAISO_PATTERN_CD, xIdx)) And _
                   CStr(apListTbl(P_CON_COL_KYUJITU_KBN, xIdx)) <> "9" Then
                    '休日・配送両方のデータがあった場合は、配送のみ表示するため処理無し(休日区分をDESCで取得している)

                Else
                    '地区名設定
                    If CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) = "0" Then
                        '全地区
                        xstrChikuName = "≪" & apListTbl(P_CON_COL_CHIKU_NM, xIdx) & "≫"
                    Else
                        '全地区以外(地区CD：地区名称)
                        xstrChikuName = apListTbl(P_CON_COL_CHIKU_CD, xIdx) & "：" & apListTbl(P_CON_COL_CHIKU_NM, xIdx)
                    End If
                    
                    If xstrOldChikuCD <> CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) Then
                        '前レコードと地区CDが違う場合、地区名称を出力
            %>                        
                        <tr><td class="cell_header_tm cell_field_tm_orange" colspan="9"><%=xstrChikuName %></td></tr>
            <%
                    End If
                    
                    If ISNULL(apListTbl(P_CON_COL_SHIMEJIKAN, xIdx)) = true then
                        xstrShimejikan = ""
                    Else
                        xstrShimejikan = CStr(apListTbl(P_CON_COL_SHIMEJIKAN, xIdx))
                    End If
                    
                    '表示内容設定
                    Select Case CStr(apListTbl(P_CON_COL_KYUJITU_KBN, xIdx))
                    Case "0":   '休日設定
                        xstrSetteiKbn = "休日"
                        xstrSetteiKbnClass = "calSetClassQColor"
                        xstrNohinbi = CStr(apListTbl(P_CON_COL_NOHINBI, xIdx))
                        xstrHacchubi = ""
                        xstrShimejikan = ""
                        xstrHikakuDate = xstrNohinbi
	                    xintSetteiKbn = P_CON_SETTEI_HAISO  '設定ボタン押下時イベント用

                    Case "1":   '配送設定
                        xstrSetteiKbn = "配送"
                        xstrSetteiKbnClass = "calSetClassHColor"
                        xstrNohinbi = CStr(apListTbl(P_CON_COL_NOHINBI, xIdx))
                        xstrHacchubi = CStr(apListTbl(P_CON_COL_HACCHUBI, xIdx))
                        xstrShimejikan = xstrShimejikan
                        xstrHikakuDate = xstrNohinbi
	                    xintSetteiKbn = P_CON_SETTEI_HAISO  '設定ボタン押下時イベント用
                    
                    Case "9":   '締時間設定
                        xstrSetteiKbn = "締時間"
                        xstrSetteiKbnClass = "calSetClassSColor"
                        xstrNohinbi = ""
                        xstrHacchubi = CStr(apListTbl(P_CON_COL_HACCHUBI, xIdx))
                        xstrShimejikan = xstrShimejikan
                        xstrHikakuDate = xstrHacchubi
	                    xintSetteiKbn = P_CON_SETTEI_SHIME  '設定ボタン押下時イベント用
                    
                    End Select
                    
                    '締時間24H表記
                    Select Case xstrShimejikan
                    Case "00:00"
                        xstrShimejikan = "24:00（00:00）"
                    Case "00:30"
                        xstrShimejikan = "24:30（00:30）"
                    Case "01:00"
                        xstrShimejikan = "25:00（01:00）"
                    Case "01:30"
                        xstrShimejikan = "25:30（01:30）"
                    Case "02:00"
                        xstrShimejikan = "26:00（02:00）"
                    Case "02:30"
                        xstrShimejikan = "26:30（02:30）"
                    Case "03:00"
                        xstrShimejikan = "27:00（03:00）"
                    Case "03:30"
                        xstrShimejikan = "27:30（03:30）"
                    Case "04:00"
                        xstrShimejikan = "28:00（04:00）"
                    End Select
                    
                    'レイヤの表示区分を設定(設定ボタン押下時イベント用)
                    If CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) <> "0" and CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = "0" Then
                        '地区の場合
                        xintHyojiKbn = P_CON_HYOJI_NOTENPO
                    Else
                        '全地区・全店舗、店舗の場合
                        xintHyojiKbn = P_CON_HYOJI_ALL
                    End If

'IE9のレイアウト崩れ防止のためインデントをずらす
            %>
<tr>
    <td style="height:28px; border-left:solid 1px #bbbbbb; background-color:#ee7600;">&nbsp;
        <!--設定ボタン押下時イベント用hidden-->
        <input type="hidden" id="hidChikuCD_<%=xIdx %>" value="<%= CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) %>" />
        <input type="hidden" id="hidChikuNM_<%=xIdx %>" value="<%= CStr(apListTbl(P_CON_COL_CHIKU_NM, xIdx)) %>" />
        <input type="hidden" id="hidTenpoCD_<%=xIdx %>" value="<%= CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) %>" />
        <input type="hidden" id="hidTenpoNM_<%=xIdx %>" value="<%= CStr(apListTbl(P_CON_COL_TENPO_NM, xIdx)) %>" />
        <input type="hidden" id="hidNohinbi_<%=xIdx %>" value="<%= xstrHikakuDate %>" />
        <input type="hidden" id="hidPatternCD_<%=xIdx %>" value="<%= CStr(apListTbl(P_CON_COL_HAISO_PATTERN_CD, xIdx)) %>" />
        <input type="hidden" id="hidPatternNM_<%=xIdx %>" value="<%= CStr(apListTbl(P_CON_COL_HAISO_PATTERN_NM, xIdx)) %>" />
        <input type="hidden" id="hidSetteiKbn_<%=xIdx %>" value="<%= xintSetteiKbn %>" />
        <input type="hidden" id="hidHyojiKbn_<%=xIdx %>" value="<%= xintHyojiKbn %>" />
    </td>
    <!--設定-->
    <%If Cstr(apstrSysDate) > xstrHikakuDate Then %>
        <!--現在日付以前の場合はボタン非活性-->
        <td class="cell_field_Light_Yellow"><img src="<%=G_CON_IMG_ICON_TMF_SETTING_GRAY %>" id="idBtn<%=xIdx %>" alt="設定済み" title="設定済み" class="img_right" /></td>
    <%Else %>
        <!--現在日付以降の場合のみボタン活性-->
        <td class="cell_field_Light_Yellow"><img src="<%=G_CON_IMG_ICON_TMF_SETTING %>" id="idBtn<%=xIdx %>" alt="設定" title="設定" class="img_right img_button" onclick="asOpenPopupInsertLayer(0, <%=xIdx %>)" /></td>
    <%End If %>
    
    <%
    If xstrOldChikuCD = CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) and xstrOldTenpoCD = CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) Then
        '前レコードと地区CD・店舗CDが同一の場合、非表示
        xDispChikuName = ""
        xDispTenpoName = ""
        xDispTenpoCode = ""
    Else
        xDispChikuName = apListTbl(P_CON_COL_CHIKU_NM, xIdx)
        xDispTenpoName = apListTbl(P_CON_COL_TENPO_NM, xIdx)
        xDispTenpoCode = apListTbl(P_CON_COL_TENPO_CD, xIdx)
    End If    
    %>
    
    <!--コード・名称-->
    <%If CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) = "0" and CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = "0" Then %>
        <!--全地区・全店舗のデータの場合は店舗名称のみ-->
        <td class="cell_field_Light_Yellow" colspan="2"><%=xDispTenpoName%></td>
    <%ElseIf CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx)) <> "0" and CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = "0" Then %>
        <!--地区のデータの場合は地区名称のみ-->
        <td class="cell_field_Light_Yellow" colspan="2"><%=xDispChikuName%></td>
    <%Else %>
        <!--各店舗のデータの場合はコードと名称出力-->
        <td class="cell_field_Light_Yellow cell_right"><%=xDispTenpoCode%></td>
        <td class="cell_field_Light_Yellow"><%=xDispTenpoName%></td>
    <%End If %>

    <!--設定区分-->
    <td class="cell_center <%=xstrSetteiKbnClass %>"><%=xstrSetteiKbn%></td>

    <!--日付(納品日)-->
    <td class="cell_center cell_field_Light_Yellow"><%=xstrNohinbi%></td>

    <!--発注日-->
    <td class="cell_center cell_field_Light_Yellow"><%=xstrHacchubi%></td>

    <!--締時間-->
    <td class="cell_center cell_field_Light_Yellow"><%=xstrShimejikan%></td>

    <!--配送ﾊﾟﾀｰﾝ名-->
    <td class="cell_center cell_field_Light_Yellow"><%=apListTbl(P_CON_COL_HAISO_PATTERN_NM, xIdx)%></td>
</tr>
            <%
                End If

                'レコード情報を比較用変数に設定
                xstrOldChikuCD = CStr(apListTbl(P_CON_COL_CHIKU_CD, xIdx))
                xstrOldTenpoCD = CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx))
                xstrOldNohinbi = CStr(apListTbl(P_CON_COL_NOHINBI, xIdx))
                xstrOldHaisoPatternCD = CStr(apListTbl(P_CON_COL_HAISO_PATTERN_CD, xIdx))
            Next %>        
        
        </table>
    <%End If %>
</div>
    <input type="hidden" id="hidIdx" value="" />
    <input type="hidden" id="hidMeisaiSearchResult" value="<% = apintDefault_ErrCd %>" />

<%
End Sub


Sub asCreateHtml_Meisai_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
%>
	<div id="divButtons" style="margin-top:10px; margin-bottom:-5px;">

		<table style="width:770px;">
		<colgroup>
			<col width="170px" />
			<col width="405px" />
			<col width="*" />
		</colgroup>
		<tr>
            <td>
                <img src="<%= G_CON_IMG_BTN_6WEEK_BEFORE %>" name="imgBefore6" alt="6週間前" title="6週間前" class="img_button">
                <img src="<%= G_CON_IMG_BTN_1WEEK_BEFORE %>" name="imgBefore1" alt="1週間前" title="1週間前" class="img_button">
            </td>
			<td class="cell_center">
                日付を直接選択することで臨時の配送・締時間設定を行うこともできます
			</td>
			<td class="cell_right">
                <img src="<%= G_CON_IMG_BTN_1WEEK_AFTER %>" name="imgAfter1" alt="1週間後" title="1週間後" class="img_button">
                <img src="<%= G_CON_IMG_BTN_6WEEK_AFTER %>" name="imgAfter6" alt="6週間後" title="6週間後" class="img_button">
			</td>
		</tr>
		</table>

		<%'ページ遷移用hidden項目 %>
        <input type="hidden" id="idhidCalYMD" value="<%=apStrCalYMD %>" /> <!-- カレンダー用の検索日付 -->
	</div>
	<br />
<%
End Sub

Sub asCreateHtml_Meisai_Search_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>

    <input type="hidden" id="hidMeisaiSearchResult" value="<% = apintDefault_ErrCd %>" />

<%	
End Sub
%>

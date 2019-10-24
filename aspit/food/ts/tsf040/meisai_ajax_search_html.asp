<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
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
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 by 森川
'************************************************************************
	Dim xDispKingakuKbn
	Dim xDispTekiyoKbn
	Dim xDispBikoKbn
	Dim xDispHacchuSai
	Dim xDispDenpyoKihyo
	Dim xKensakuInfo(2, 2)
	Dim xIdx
	Dim xIdx2
	Dim xFrameWidth
	
	For xIdx = 0 To 2
	    For xIdx2 = 0 To 2
	        xKensakuInfo(xIdx, xIdx2) = "&nbsp;"
	    Next
	Next

	xIdx = 0

    '金額表示区分
    If xintKingakuFlg = 1 and apstrWkComType <> CON_TENPO Then
        Select Case xintKingaku
        Case P_CON_KINGAKU_HONBU
            xDispKingakuKbn = "本部仕入金額"
        Case P_CON_KINGAKU_TENPO
            xDispKingakuKbn = "店舗仕入金額"
        End Select

        xKensakuInfo(xIdx, 0) = "金額表示区分"
        xKensakuInfo(xIdx, 1) = "："
        xKensakuInfo(xIdx, 2) = xDispKingakuKbn
        xIdx = xIdx + 1
    End If

    '摘要
    If xintTekiyoFlg = 1 Then
        Select Case xintTekiyo
        Case P_CON_TEKIYO_ON
            xDispTekiyoKbn = "有"
        Case P_CON_TEKIYO_OFF
            xDispTekiyoKbn = "無"
        Case Else
            xDispTekiyoKbn = "全て"
        End Select

        xKensakuInfo(xIdx, 0) = "摘要"
        xKensakuInfo(xIdx, 1) = "："
        xKensakuInfo(xIdx, 2) = xDispTekiyoKbn
        xIdx = xIdx + 1
    End If
    
    '備考
    If xintBikoFlg = 1 Or (cfEqDeviceType(G_CON_DEVICE_PC) And xintSoftoMeritUseFlg = 1)  Then
        Select Case xintBiko
        Case P_CON_BIKO_ON
            xDispBikoKbn = "有"
        Case P_CON_BIKO_OFF
            xDispBikoKbn = "無"
        Case Else
            xDispBikoKbn = "全て"
        End Select

        xKensakuInfo(xIdx, 0) = "備考"
        xKensakuInfo(xIdx, 1) = "："
        xKensakuInfo(xIdx, 2) = xDispBikoKbn
        xIdx = xIdx + 1
    End If

    '発注差異
    Select Case xintHacchu
    Case P_CON_HACCHU_ON
        xDispHacchuSai = "有"
    Case P_CON_HACCHU_OFF
        xDispHacchuSai = "無"
    Case Else
        xDispHacchuSai = "全て"
    End Select

    '伝票起票
    Select Case xintDenpyo
    Case P_CON_DENPYO_HACCHU
        xDispDenpyoKihyo = "発注伝票"
    Case P_CON_DENPYO_SINKI
        xDispDenpyoKihyo = "新規伝票起票"
    Case Else
        xDispDenpyoKihyo = "全て"
    End Select

    If apstrWkComType = CON_TENPO or xIdx = 0 Then
        '店舗ログイン時or金額表示区分、備考、摘要が非表示の場合
        xFrameWidth = "800"
    Else
        xFrameWidth = "940px"
    End If
	%>
	
    <div id="divInfo" class="divKensakuFrame" style="height:auto; width:<%=xFrameWidth%>; padding:10px;">
        <%If apstrWkComType = CON_TENPO Then %>
            <%'店舗ログイン時 %>
            <table width="100%">
            <tr>
	            <td class="cell_left">仕入日</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left" colspan="4"><%= xstrShiireDate_Jyoken %></td>
                <td class="cell_left">伝票起票</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xDispDenpyoKihyo %></td>
            </tr>
            <tr>
                <td width="80px" class="cell_left">部門名</td>
                <td width="10px" class="cell_left">：</td>
	            <td width="180px" class="cell_left"><%= xstrBumonNm %></td>
	            <td width="100px" class="cell_left">配送ﾊﾟﾀｰﾝ名</td>
	            <td width="10px" class="cell_left">：</td>
		        <td width="180px" class="cell_left"><%= xstrHaisoNm %></td>
                <td width="90px" class="cell_left"><%=xKensakuInfo(0, 0) %></td>
                <td width="10px" class="cell_left"><%=xKensakuInfo(0, 1) %></td>
                <td width="120px" class="cell_left"><%=xKensakuInfo(0, 2) %></td>
            </tr>
            <tr>
                <td class="cell_left">仕入先名</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xstrShiiresakiNm %></td>
                <td class="cell_left">発注差異</td>
                <td class="cell_left">：</td>
                <td class="cell_left"><%= xDispHacchuSai %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 2) %></td>
            </tr>
            </table>
        <%Else %>
            <%'店舗ログイン時以外 %>
            <table width="100%">
            <tr>
	            <td class="cell_left">仕入日</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left" colspan="4"><%= xstrShiireDate_Jyoken %></td>
	            <td class="cell_left">配送ﾊﾟﾀｰﾝ名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrHaisoNm %></td>
			    <%If xIdx <> 0 Then %>
                    <td class="cell_left"><%=xKensakuInfo(0, 0) %></td>
                    <td class="cell_left"><%=xKensakuInfo(0, 1) %></td>
                    <td class="cell_left"><%=xKensakuInfo(0, 2) %></td>
                <%End If %>
            </tr>
            <tr>
                <%If apintFcMode = G_CON_FC_MODE_SER Then %>
                    <%'ザーログイン時 %>
                    <td width="75px" class="cell_left">企業名（E）</td>
                    <td width="10px" class="cell_left">：</td>
	                <td width="200px" class="cell_left"><%= xstrKigyoNm%></td>
                <%Else %>
                    <%'本部ログイン時 %>
                    <td width="75px" class="cell_left">店舗名</td>
                    <td width="10px" class="cell_left">：</td>
	                <td width="200px" class="cell_left"><%= xstrTenpoNm %></td>
                <%End If %>
                <td width="70px" class="cell_left">部門名</td>
                <td width="10px" class="cell_left">：</td>
	            <td width="140px" class="cell_left"><%= xstrBumonNm %></td>
                <td width="80px" class="cell_left">発注差異</td>
                <td width="10px" class="cell_left">：</td>
                <td width="140px" class="cell_left"><%= xDispHacchuSai %></td>
			    <%If xIdx <> 0 Then %>
                    <td width="90px" class="cell_left"><%=xKensakuInfo(1, 0) %></td>
                    <td width="10px" class="cell_left"><%=xKensakuInfo(1, 1) %></td>
                    <td width="90px" class="cell_left"><%=xKensakuInfo(1, 2) %></td>
                <%End If %>
            </tr>
            <tr>
                <%If apintFcMode = G_CON_FC_MODE_SER Then %>
                    <%'ザーログイン時 %>
                    <td class="cell_left">店舗名</td>
                    <td class="cell_left">：</td>
	                <td class="cell_left"><%= xstrTenpoNm %></td>
                <%Else %>
                    <%'本部ログイン時 %>
                    <td class="cell_left">&nbsp;</td>
                    <td class="cell_left">&nbsp;</td>
	                <td class="cell_left">&nbsp;</td>
                <%End If %>
                <td class="cell_left">仕入先名</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xstrShiiresakiNm %></td>
                <td class="cell_left">伝票起票</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xDispDenpyoKihyo %></td>
			    <%If xIdx <> 0 Then %>
                    <td class="cell_left"><%=xKensakuInfo(2, 0) %></td>
                    <td class="cell_left"><%=xKensakuInfo(2, 1) %></td>
                    <td class="cell_left"><%=xKensakuInfo(2, 2) %></td>
                <%End If %>
            </tr>
            </table>
        <%End If %>
        

		<%
		'ページ遷移用hidden項目 
		%>
        <input type="hidden" id="hidWorkCreateDate"	value="<%= apstrWorkCreateDate %>">    <!--ワーク作成日時 -->
		<input type="hidden" id="hidShiireDate_Kikan"	value="<%= xintShiireDate_Kikan %>">    <!--仕入日検索期間 -->
		<input type="hidden" id="hidShiireDate_From"    value="<%= xstrShiireDate_From %>">     <!--仕入日(From) -->
		<input type="hidden" id="hidShiireDate_To"	value="<%= xstrShiireDate_To %>">           <!--仕入日(To) -->
		<input type="hidden" id="hidKigyo"		    value="<%= xlngKigyo %>">           <!--企業CD -->
		<input type="hidden" id="hidTenpo"		    value="<%= xintTenpoIdx %>">        <!--店舗INDEX -->
		<input type="hidden" id="hidBumon"		    value="<%= xintBumon %>">           <!--部門CD -->
		<input type="hidden" id="hidBumonNm"		value="<%= xstrBumonNm %>">         <!--部門名称 -->
		<input type="hidden" id="hidShiiresaki"		value="<%= xlngShiiresaki %>">      <!--仕入先CD -->
		<input type="hidden" id="hidShiiresakiNm"	value="<%= xstrShiiresakiNm %>">    <!--仕入先名称 -->
		<input type="hidden" id="hidHaiso"		    value="<%= xintHaiso %>">           <!--配送パターンCD -->
		<input type="hidden" id="hidHaisoNm"		value="<%= xstrHaisoNm %>">         <!--配送パターン名称 -->
		<input type="hidden" id="hidKingaku" 		value="<%= xintKingaku %>">         <!--金額表示区分 -->
        <input type="hidden" id="hidDenpyoFlg"      value="<%= xintDenpyoFlg %>">       <!--伝票番号検索指定 -->
		<input type="hidden" id="hidDenpyoBango_From"  	value="<%= xlngDenpyoNo_From %>">   <!--伝票番号(FROM) -->
		<input type="hidden" id="hidDenpyoBango_To" value="<%= xlngDenpyoNo_To %>">     <!--伝票番号(TO) -->
		<input type="hidden" id="hidDenpyoBango"  	value="<%= xstrDenpyoNo %>">        <!--伝票番号(範囲指定) -->
        <input type="hidden" id="hidHacchushoKenNohinshoNoKubun"   value="<%= xintHacchushoKenNohinshoNoKubun %>">       <!--発注書兼納品書No.検索指定 -->
		<input type="hidden" id="hidHacchushoKenNohinshoNo_From"   value="<%= xlngHacchushoKenNohinshoNo_From %>">   <!--発注書兼納品書No.(FROM) -->
		<input type="hidden" id="hidHacchushoKenNohinshoNo"  	   value="<%= xstrHacchushoKenNohinshoNo %>">        <!--発注書兼納品書No.(範囲指定) -->
		<input type="hidden" id="hidTekiyo"		    value="<%= xintTekiyo %>">          <!--摘要 -->
		<input type="hidden" id="hidBiko"		    value="<%= xintBiko %>">            <!--備考 -->
		<input type="hidden" id="hidBikoWordKubun"		value="<%= xintBikoWordKubun %>">   <!--備考(検索指定) -->
		<input type="hidden" id="hidBikoWord"		    value="<%= xstrBikoWord %>">        <!--備考(検索文言) -->
		<input type="hidden" id="hidHacchu"		    value="<%= xintHacchu %>">          <!--発注差異 -->
		<input type="hidden" id="hidDenpyo"		    value="<%= xintDenpyo %>">          <!--伝票起票 -->
		<input type="hidden" id="hidKingakuKbn"		value="<%= xintKingakuFlg %>">      <!--金額表示区分非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidTekiyoKbn"		value="<%= xintTekiyoFlg %>">       <!--摘要非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidBikoKbn"		value="<%= xintBikoFlg %>">         <!--備考非表示ﾌﾗｸﾞ -->
    	<input type="hidden" id="hidKitenDay"       value="<%= apstrKitenDay %>">
		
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
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xIdx
	Dim xBGColor
	Dim xstrKenpinKbn
    Dim xstrBiko
    Dim xstrTekiyo
    Dim xstrHacchuSai
%>
	<%
	Call asCreateHtml_Meisai_Search_Header()
	%>
	<div id="idDisplayMeisai" style="width:100%;">

    <table class="tbl_radius tbl_shadow tbl_border">

	<!-- ヘッダ部 -->
    <tr>
        <td class="cell_header" align="center" nowrap>
			自動
        </td>
        <td class="cell_header" align="center" nowrap>
    		発注差異
        </td>
        <td class="cell_header" align="center" nowrap>
	        伝票起票
        </td>
        <%If apintFcMode = G_CON_FC_MODE_SER Then %>
            <td class="cell_header" align="center" nowrap>
	            企業名
            </td>
        <%End If %>
        <%If xintTekiyoFlg = 1 Then %>
            <td class=" cell_header" align="center" nowrap>
	            摘要
            </td>
        <%End If %>
        <%If xintSoftoMeritUseFlg = 1 Then %>
            <td class=" cell_header" align="center" nowrap>
	            発注書兼<br />納品書No.
            </td>
        <%End If %>
        <td class="cell_header" align="center" nowrap>
	        伝票番号
        </td>
        <td class="cell_header" align="center" nowrap>
            仕入金額
        </td>
        <td class="cell_header" align="center" nowrap>
	        仕入日
        </td>
        <td class="cell_header" align="center" nowrap>
	        店舗名
        </td>
        <td class="cell_header" align="center" nowrap>
	        部門名
        </td>
        <td class="cell_header" align="center" nowrap>
		    仕入先名
        </td>
        <td class="cell_header" align="center" nowrap>
    		配送ﾊﾟﾀｰﾝ名
        </td>
        <td class="cell_header" align="center" nowrap>
    		仕入先<BR />伝票番号
        </td>
        <%If xintBikoFlg = 1 Or (cfEqDeviceType(G_CON_DEVICE_PC) And xintSoftoMeritUseFlg = 1) Then %>
            <td class="cell_header" align="center" nowrap>
    		    備考
            </td>
        <%End If %>
    </tr>

	<!-- データ部 -->
	<%
	For xIdx = 0 To ubound(apListTbl,2)
        '背景色の設定
        xBGColor = "cell_field"
        If xIdx mod 2 = 0 Then
            xBGColor = "cell_field_odd"
        End If

        '検品区分の設定
        Select Case CLng(apListTbl(P_CON_COL_KENPIN_KBN, xIdx))
        Case 1
            xstrKenpinKbn = "委任"
        Case 2
            xstrKenpinKbn = "初回"
        Case 3
            xstrKenpinKbn = "発注分"
        Case 4
            xstrKenpinKbn = "変更無"
        Case Else
            xstrKenpinKbn = "&nbsp;"
        End Select
        
        '備考の設定
        If apListTbl(P_CON_COL_BIKO_URI, xIdx) = "" Then
            If apListTbl(P_CON_COL_BIKO, xIdx) = "" Then
                xstrBiko = "&nbsp;"
            Else
                xstrBiko = "企)&nbsp;" & apListTbl(P_CON_COL_BIKO, xIdx)
            End If
        Else
            xstrBiko = "仕)&nbsp;" & apListTbl(P_CON_COL_BIKO_URI, xIdx)
        End If

        '摘要の設定
        If CLng(apListTbl(P_CON_COL_TEKIYO, xIdx)) = 1 Then
            xstrTekiyo = "有"
        Else
            xstrTekiyo = "&nbsp;"
        End If

        '発注差異の設定
        If CLng(apListTbl(P_CON_COL_HACCHUSAI, xIdx)) >= 1 Then
            xstrHacchuSai = "有"
        Else
            xstrHacchuSai = "&nbsp;"
        End If
    %>
        <tr>
            <!-- 自動 -->
            <td class="<%=xBGColor %> cell_center" nowrap>
                <%= xstrKenpinKbn%>
            </td>
            <!-- 発注差異 -->
            <td class="<%=xBGColor %> cell_center" nowrap>
                <%= xstrHacchuSai%>
            </td>
            <!-- 伝票起票 -->
            <td class="<%=xBGColor %> cell_center" nowrap>
                <%= apListTbl(P_CON_COL_DENPYO_KIHYO, xIdx)%>
            </td>
        <%If apintFcMode = G_CON_FC_MODE_SER Then %>
            <!-- 企業名 -->
            <td class="<%=xBGColor %> cell_left" nowrap>
                <%= apListTbl(P_CON_COL_KIGYO_NAME, xIdx)%>
            </td>
        <%End If %>
        <%If xintTekiyoFlg = 1 Then %>
            <!-- 摘要 -->
            <td class="<%=xBGColor %> cell_center" nowrap>
                <%= xstrTekiyo%>
            </td>
        <%End If %>
        <%If xintSoftoMeritUseFlg = 1 Then %>
            <!-- 発注書兼納品書番号 -->
            <td class="<%=xBGColor %> cell_right" nowrap>
                <% If CStr(apListTbl(P_CON_COL_HACCHUSHO_KEN_BAN, xIdx)) <> "0" Then %>
                    <%= apListTbl(P_CON_COL_HACCHUSHO_KEN_BAN, xIdx)%>
                <% End If %>
            </td>
        <%End If %>
            <!-- 伝票番号 -->
            <td class="<%=xBGColor %> cell_right" nowrap>
                <span class="forLinkText" onclick="asjSubmit('<%=apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%>','<%=apListTbl(P_CON_COL_KIGYO_CD, xIdx)%>');">
                    <%= apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%></span>
            </td>
            <!-- 仕入金額 -->
            <td class="<%=xBGColor %> cell_right" nowrap>
                <%= cfCommaEditing(apListTbl(P_CON_COL_SHIIRE_KINGAKU, xIdx), 0)%>
            </td>
            <!-- 仕入日 -->
            <td class="<%=xBGColor %> cell_right" nowrap>
                <%= Right(apListTbl(P_CON_COL_SHIIRE_DATE, xIdx), 5)%>
            </td>
            <!-- 店舗名 -->
            <td class="<%=xBGColor %> cell_left" nowrap>
                <%= apListTbl(P_CON_COL_TENPO_NAME, xIdx)%>
            </td>
            <!-- 部門名 -->
            <td class="<%=xBGColor %> cell_left" nowrap>
                <%= apListTbl(P_CON_COL_BUMON_NAME, xIdx)%>
            </td>
            <!-- 仕入先名 -->
            <td class="<%=xBGColor %> cell_left" nowrap>
                <%= apListTbl(P_CON_COL_SHIIRE_NAME, xIdx)%>
            </td>
            <!-- 配送ﾊﾟﾀｰﾝ名 -->
            <td class="<%=xBGColor %> cell_left" nowrap>
                <%= apListTbl(P_CON_COL_HAISOU_NAME, xIdx)%>
            </td>
            <!-- 仕入先伝票番号 -->
            <td class="<%=xBGColor %> cell_right" nowrap>
                <%= apListTbl(P_CON_COL_SHIIRE_DENPYO_NO, xIdx)%>
            </td>
        <%If xintBikoFlg = 1 Or (cfEqDeviceType(G_CON_DEVICE_PC) And xintSoftoMeritUseFlg = 1) Then %>
            <!-- 備考 -->
            <td class="<%=xBGColor %> cell_left" nowrap>
                <%= xstrBiko%>
            </td>
        <%End If %>

        </tr>

    <%Next %>
    </table>
    </div>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*  更新履歴    : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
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

		<table style="width:800px;">
		<tr>
			<td width="80%" class="cell_center">
				<table>
				<tr>
					<td width="10%" class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td width="10%" class="cell_center">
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
					<td width="10%" class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="afPageMove(this);" />
					</td>
					<td width="10%" class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="afPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>
			<td width="20%" class="cell_right">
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
        <input type="hidden" id="hidRcdNumber"      value="<%= apintRcdNumber %>" >
	</div>
	<br />
<%
End Sub
%>

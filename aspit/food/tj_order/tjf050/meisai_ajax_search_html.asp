<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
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
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.12.3  発注区分対象追加対応 by 藤本
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208)(colgroup廃止対応) by 藤本
'************************************************************************
	Dim xDispHidukeLbl
	Dim xDispTankaSai
	Dim xDispTekiyoKbn
	Dim xDispBikoKbn
	Dim xDispHacchuKbn
	Dim xKensakuInfo(2, 2)
	Dim xIdx
	Dim xIdx2
	
	'日付指定
	Select Case xintHiduke
	Case P_CON_HIDUKE_NOHINBI
	    xDispHidukeLbl = xstrHidukeLbl
	Case Else
	    xDispHidukeLbl = "ﾋﾟｯｷﾝｸﾞ日"
	End Select
	
	'マスタ単価差異
    Select Case xintTankaSai
    Case P_CON_TANKASAI_ON
        xDispTankaSai = "差異有"
    Case P_CON_TANKASAI_OFF
        xDispTankaSai = "差異無"
    Case Else
        xDispTankaSai = "全て"
    End Select
	
	For xIdx = 0 To 2
	    For xIdx2 = 0 To 2
	        xKensakuInfo(xIdx, xIdx2) = "&nbsp;"
	    Next
	Next
	
	xIdx = 0
	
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
    
    If xintBikoFlg = 1 Then
        '備考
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
    
    '発注区分対象
    If xintHacchuKbnFlg = 1 Then
        Select Case xintHacchuKbn
        Case P_CON_HATTYU_KBN_ALL
            xDispHacchuKbn = "全て"
        Case P_CON_HATTYU_KBN_NORMAL
            xDispHacchuKbn = "通常発注分"
        Case Else
            xDispHacchuKbn = "通常締後の追加発注分のみ"
        End Select

        xKensakuInfo(xIdx, 0) = "発注区分対象"
        xKensakuInfo(xIdx, 1) = "："
        xKensakuInfo(xIdx, 2) = xDispHacchuKbn
        xIdx = xIdx + 1
    End If
    
	%>
	
    <div id="divInfo" class="divKensakuFrame" style="height:auto; width:900px; padding:10px;">
        <table width="100%">
             <tr>
                <td width="80px" class="cell_left"><%=xDispHidukeLbl %></td>
                <td width="10px" class="cell_left">：</td>
	            <td width="290px" class="cell_left"><%= xstrShiteiDate_Jyoken %></td>
                <td width="100px" class="cell_left">科目名</td>
                <td width="10px" class="cell_left">：</td>
	            <td width="190px" class="cell_left"><%= xstrKamokuNm %></td>
                <td width="100px" class="cell_left"><%=xKensakuInfo(0, 0) %></td>
                <td width="10px" class="cell_left"><%=xKensakuInfo(0, 1) %></td>
                <td width="80px" class="cell_left"><%=xKensakuInfo(0, 2) %></td>
            </tr>
            <tr>
                <td class="cell_left">企業名</td>
                <td class="cell_left">：</td>
                <td class="cell_left"><%= xstrKigyoNm %></td>
                <td class="cell_left">配送ﾊﾟﾀｰﾝ名</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xstrHaisoPatternNm %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 2) %></td>
            </tr>
            <tr>
                <td class="cell_left">店舗名</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xstrTenpoNm %></td>
                <td class="cell_left">マスタ単価差異</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xDispTankaSai %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 2) %></td>
            </tr>
        </table>

		<%
		'ページ遷移用hidden項目 
		%>
		<input type="hidden" id="hidHiduke"		        value="<%= xintHiduke %>">          <!--日付指定 -->
		<input type="hidden" id="hidHidukeLbl"		    value="<%= xstrHidukeLbl %>">       <!--指定日ラベル -->
		<input type="hidden" id="hidShiteiDate_Kikan"	value="<%= xintShiteiDate_Kikan %>">    <!--指定日検索期間 -->
		<input type="hidden" id="hidStartDate"		    value="<%= xstrStartDate %>">       <!--指定日(From) -->
		<input type="hidden" id="hidEndDate"            value="<%= xstrEndDate%>"           <!--指定日(To) -->
		<input type="hidden" id="hidKigyoCD"		    value="<%= xlngKigyoCD %>">         <!--企業CD -->
		<input type="hidden" id="hidKigyoNm"		    value="<%= xstrKigyoNm %>">         <!--企業名称 -->
		<input type="hidden" id="hidTenpoCD"		    value="<%= xstrTenpoCD %>">         <!--店舗CD -->
		<input type="hidden" id="hidTenpoNm"	        value="<%= xstrTenpoNm %>">         <!--店舗名称 -->
		<input type="hidden" id="hidKamokuCD"		    value="<%= xintKamokuCD %>">        <!--科目CD -->
		<input type="hidden" id="hidKamokuNm"		    value="<%= xstrKamokuNm %>">        <!--科目名称 -->
		<input type="hidden" id="hidHaisoPatternCD"		value="<%= xintHaisoPatternCD %>">  <!--配送パターンCD -->
		<input type="hidden" id="hidHaisoPatternNm"		value="<%= xstrHaisoPatternNm %>">  <!--配送パターン名称 -->
        <input type="hidden" id="hidDenpyoType"         value="<%= xintDenpyoType%>"        <!--検索伝票番号種類 -->
        <input type="hidden" id="hidDenpyoFlg"          value="<%= xintDenpyoFlg %>">       <!--伝票番号検索指定 -->
		<input type="hidden" id="hidDenpyoBango_From"   value="<%= xlngDenpyoNo_From %>">   <!--伝票番号(FROM) -->
		<input type="hidden" id="hidDenpyoBango_To"     value="<%= xlngDenpyoNo_To %>">     <!--伝票番号(TO) -->
		<input type="hidden" id="hidDenpyoBango"  	    value="<%= xstrDenpyoNo %>">        <!--伝票番号(範囲指定) -->
        <input type="hidden" id="hidHacchushoKenNohinshoNoKubun"   value="<%= xintHacchushoKenNohinshoNoKubun %>">       <!--発注書兼納品書No.検索指定 -->
		<input type="hidden" id="hidHacchushoKenNohinshoNo_From"   value="<%= xlngHacchushoKenNohinshoNo_From %>">   <!--発注書兼納品書No.(FROM) -->
		<input type="hidden" id="hidHacchushoKenNohinshoNo"  	   value="<%= xstrHacchushoKenNohinshoNo %>">        <!--発注書兼納品書No.(範囲指定) -->
		<input type="hidden" id="hidTekiyo"		        value="<%= xintTekiyo %>">          <!--摘要 -->
		<input type="hidden" id="hidBiko"		        value="<%= xintBiko %>">            <!--備考 -->
		<input type="hidden" id="hidBikoWordKubun"		value="<%= xintBikoWordKubun %>">   <!--備考(検索指定) -->
		<input type="hidden" id="hidBikoWord"		    value="<%= xstrBikoWord %>">        <!--備考(検索文言) -->
		<input type="hidden" id="hidHacchuKbn"	        value="<%= xintHacchuKbn %>">       <!--発注区分 -->
		<input type="hidden" id="hidTekiyoKbn"		    value="<%= xintTekiyoFlg %>">       <!--摘要非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidBikoKbn"		    value="<%= xintBikoFlg %>">         <!--備考非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidHacchuKbnFlg"	    value="<%= xintHacchuKbnFlg %>">    <!--発注区分非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidPickingbiKbn"		value="<%= xintPickingbiFlg %>">    <!--ﾋﾟｯｷﾝｸﾞ日非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidTankaSai"		    value="<%= xintTankaSai %>">        <!--マスタ単価差異 -->
		<input type="hidden" id="hidTankaHaneiCnt"      value="<%= xTankaHaneiCnt %>">      <!--出荷確定対象件数 -->
		<input type="hidden" id="hidEigyoshoDispFlg"    value="<%= xEigyoshoDispFlg %>">    <!--営業所名非表示ﾌﾗｸﾞ -->
    	<input type="hidden" id="hidSysDate"            value="<%= apstrSysDate %>">
		
    </div>
	<br />

<%
End Sub


Sub asCreateHtml_Meisai_Search_Main()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xIdx
	Dim xBGColor
    
    Dim xDisabled
    Dim xCheckCnt
    Dim xChecked
    Dim xDenpyoNaiyo
    Dim xBiko
    Dim xTekiyo
    Dim xstrMstTankaSai
    Dim xstrKbn
    
    
    Dim xChkboxVal
    Dim xAlign
%>
	<%
	Call asCreateHtml_Meisai_Search_Header()
	%>

    <%'チェックボックス「全選択」「全選択解除」を制御 %>
    <%	Call csChkChgVal("frmMeisai.chkKenpin") %>

	<div id="idDisplayMeisai" style="width:Auto;">
    <form name="frmMeisai">
    
    <table class="tbl_radius tbl_shadow" style="border: 1px gray solid;">
	<!-- ヘッダ部 -->
    <tr>
        <%If xintHacchuKbnFlg = 1 Then %>
            <td class="cell_header" align="center" nowrap>
    		    発注区分<br />対象
            </td>
        <%End If %>
        <td class="cell_header" align="center" nowrap>
			マスタ<br />単価反映
        </td>
        <%If xEigyoshoDispFlg = 1 Then %>
            <td class="cell_header" align="center" nowrap>
<!--			    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'divKomokuEigyshoName')">営業所名</span> -->
			    営業所名
            </td>
        <%End If %>
        <td class="cell_header" align="center" nowrap>
    		マスタとの<br />単価差異
        </td>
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
            区分
        </td>
        <td class="cell_header" align="center" nowrap>
	        <%=xstrHidukeLbl %>
        </td>
        <%If xintPickingbiFlg = 1 Then %>
            <td class="cell_header" align="center" nowrap>
	            ﾋﾟｯｷﾝｸﾞ日
            </td>
        <%End If %>
        <td class="cell_header" align="center" nowrap>
	        企業名
        </td>
        <td class="cell_header" align="center" nowrap>
	        店舗名
        </td>
        <td class="cell_header" align="center" nowrap>
	        部門名
        </td>
        <td class="cell_header" align="center" nowrap>
    		配送ﾊﾟﾀｰﾝ名
        </td>
        <td class="cell_header" align="center" nowrap>
    		出荷金額
        </td>
        <td class="cell_header" align="center" nowrap>
    		自社<br />伝票番号
        </td>
        <td class="cell_header" align="center" nowrap>
	        伝票起票
        </td>
        <%If xintBikoFlg = 1 Then %>
            <td class="cell_header" align="center" nowrap>
    		    備考
            </td>
        <%End If %>
        <td class="cell_header" align="center" nowrap>
<!--		    <span class="spanDescriptionLink" onclick="cfShowDescription(this,'divKomokuDenpyoNaiyo')">伝票内容</span> -->
		    伝票内容
        </td>
    </tr>

	<!-- データ部 -->
	<%
	xCheckCnt=0
	For xIdx = 0 To ubound(apListTbl,2)
		'買掛締、在庫締チェック 
		xDisabled = ""
		xDenpyoNaiyo = "&nbsp;"

        'チェックON/OFF判断(ﾏｽﾀ単価反映ﾌﾗｸﾞが1ならチェックON)
		If CLng(apListTbl(P_CON_COL_MST_TANKAHANEI_FLG,xIdx)) = 1 Then
			xChecked="checked"
			xCheckCnt = xCheckCnt + 1
		Else
			xChecked = ""
		End If

		'新規伝票チェック
		If CStr(apListTbl(P_CON_COL_JISHA_DENPYO_NO, xIdx)) = P_CON_HENPIN_DISP Then
			'新規伝票
			xBGColor = P_CON_HENPIN_COLOR
			xAlign = "cell_center"
		Else
			xBGColor = REFER_TABLE_FIELD
			xAlign = "cell_right"
		End If

        '伝票制御チェック(伝票制御区分ﾌﾗｸﾞが1なら非活性)
		If CLng(apListTbl(P_CON_COL_DENPYOSEIGYO_FLG,xIdx)) = 1 Then
	    	xDisabled = "disabled"
	    	xDenpyoNaiyo = P_CON_LABEL_DENPYO_SEIGYO
		End If

		If CLng(apListTbl(P_CON_COL_KAIKAKESHIME_FLG, xIdx)) = 1 Then
    		'買掛締済み
	    	xDisabled = "disabled"
			xDenpyoNaiyo = P_CON_LABEL_KAIKAKEJIME
		End If
		
		xstrMstTankaSai = "有"
		If CLng(apListTbl(P_CON_COL_MST_TANKA_SAI, xIdx)) = 0 Then
    		'ﾏｽﾀ単価差異="無"
	    	xDisabled = "disabled"
    		xstrMstTankaSai = "&nbsp;"
		End If
		
		'摘要欄表示内容の設定
		If CLng(apListTbl(P_CON_COL_TEKIYO, xIdx)) = 1 Then
		    xTekiyo = "有"
		Else
		    xTekiyo = "&nbsp;"
        End If

	    '区分
	    Select Case CLng(apListTbl(P_CON_COL_DENPYO_KBN, xIdx))
	    Case 1
	        xstrKbn = "返品"
	    Case 3
	        xstrKbn = "値引"
	    Case Else
	        xstrKbn = "　"
	    End Select
	    
	    '備考欄表示内容の設定
	    If CStr(apListTbl(P_CON_COL_SHIIRE_BIKO, xIdx)) <> "" Then
	        xBiko = "企)" & CStr(apListTbl(P_CON_COL_SHIIRE_BIKO, xIdx))
        Else
    	    If CStr(apListTbl(P_CON_COL_URIAGE_BIKO, xIdx)) <> "" Then
	            xBiko = "仕)" & CStr(apListTbl(P_CON_COL_URIAGE_BIKO, xIdx))
	        Else
	            xBiko = "&nbsp;"
	        End If
        End If
	     
		'出荷確定チェックボックスのValue値(企業CD:8桁+伝票番号:8桁)
		xChkboxVal = "'" & cfZeroFill(CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)), 8) & cfZeroFill(CLng(apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)), 8) & "'"
    %>
	    <tr bgcolor="<% = xBGColor %>">
			<!--発注区分対象-->
	        <%If xintHacchuKbnFlg = 1 Then %>
	            <td class="cell_NoColor cell_center" nowrap>
	                <% If( CDbl(apListTbl(P_CON_COL_HACCHU_KBN_TAISHO, xIdx)) = 1 )Then %>
	                	<% = P_CON_TUIKAHACCHU_IMG %>
	                <% End If %>
	            </td>
	        <%End If %>
			<!--ﾏｽﾀ単価反映-->
            <td class="cell_NoColor cell_center" nowrap>
                <input type="checkbox" value="<%=xChkboxVal %>" id="idchkKenpin_<%=xIdx%>" name="chkKenpin" <%=xChecked%> <%=xDisabled%> />
            </td>
        <%If xEigyoshoDispFlg = 1 Then %>
            <!-- 営業所名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= apListTbl(P_CON_COL_EIGYOSHO_NM, xIdx)%>
            </td>
        <%End If %>
			<!--マスタとの単価差異-->
            <td class="cell_NoColor cell_center" nowrap>
                <%= xstrMstTankaSai%>
            </td>
        <%If xintTekiyoFlg = 1 Then %>
            <!-- 摘要 -->
            <td class="cell_NoColor cell_center" nowrap>
                <%= xTekiyo%>
            </td>
        <%End If %>
        <%If xintSoftoMeritUseFlg = 1 Then %>
            <!-- 発注書兼納品書番号 -->
            <td class="cell_NoColor cell_right" nowrap>
                <% If CStr(apListTbl(P_CON_COL_HACCHUSHO_KEN_BAN, xIdx)) <> "0" Then %>
                    <%= apListTbl(P_CON_COL_HACCHUSHO_KEN_BAN, xIdx)%>
                <% End If %>
            </td>
        <%End If %>
            <!-- 伝票番号 -->
            <td class="cell_NoColor cell_right" nowrap>
                <span class="forLinkText" onclick="asjSubmit('<%=apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%>', '<%=apListTbl(P_CON_COL_KIGYO_CD, xIdx)%>');">
                    <%= apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%></span>
            </td>
            <!-- 区分 -->
            <td class="cell_NoColor cell_center" nowrap>
                <%= xstrKbn%>
            </td>
            <!-- 納品日 -->
            <td class="cell_NoColor cell_right" nowrap>
                <%= Right(apListTbl(P_CON_COL_SHUKKA_DATE, xIdx), 5)%>
            </td>
        <%If xintPickingbiFlg = 1 Then %>
            <!-- ﾋﾟｯｷﾝｸﾞ日 -->
            <td class="cell_NoColor cell_right" nowrap>
                <%= Right(apListTbl(P_CON_COL_PICKING_DATE, xIdx), 5)%>
            </td>
        <%End If %>
            <!-- 企業名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= apListTbl(P_CON_COL_KIGYO_NM, xIdx)%>
            </td>
            <!-- 店舗名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= apListTbl(P_CON_COL_TENPO_NM, xIdx)%>
            </td>
            <!-- 部門名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= apListTbl(P_CON_COL_BUMON_NM, xIdx)%>
            </td>
            <!-- 配送ﾊﾟﾀｰﾝ名 -->
            <td class="cell_NoColor cell_left" nowrap>
               <%= apListTbl(P_CON_COL_HAISO_PATTERN_NM, xIdx)%>
            </td>
            <!-- 出荷金額 -->
            <td class="cell_NoColor cell_right" nowrap>
                <%= FormatNumber(apListTbl(P_CON_COL_SHUKKA_KINGAKU, xIdx), 0, -1, 0, -1)%>
            </td>
            <!-- 自社伝票番号 -->
            <td class="cell_NoColor <%=xAlign %>" nowrap>
                <%= apListTbl(P_CON_COL_JISHA_DENPYO_NO, xIdx)%>
            </td>
            <!-- 伝票起票 -->
            <td class="cell_NoColor cell_center" nowrap>
                <%= apListTbl(P_CON_COL_DENPYO_KIHYO, xIdx)%>
            </td>
        <%If xintBikoFlg = 1 Then %>
            <!-- 備考 -->
            <td class="cell_NoColor cell_left" nowrap>
                 <%= xBiko%>
            </td>
        <%End If %>
            <!-- 伝票内容 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= xDenpyoNaiyo%>
            </td>
        </tr>
    <%Next %>
    </table>
    <table border="0" style="margin:5px;" cellspacing="0" cellpadding="0">
	    <tr height="10px">
	        <td width="15px" bgcolor="<%=P_CON_HENPIN_COLOR%>"></td>
	        <td><span style="color:red;">企業にて起票された伝票です</span></td>
	    </tr>
	    <%If xintHacchuKbnFlg = 1 Then %>
	    <tr height="10px">
	        <td width="15px" align="center"><% = P_CON_TUIKAHACCHU_IMG %></td>
	        <td><span style="color:red;">通常締後の追加発注の伝票です</span></td>
	    </tr>
	    <% End If %>
    </table>
    </form>
    </div>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Header()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	Dim xIdx
	Dim xPage				'現在ページ
	Dim xPageMax			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
    Dim xVisibleBtnCheckAll
    		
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

	'全選択・選択解除の表示可否
	xVisibleBtnCheckAll = "hidden"
	'買掛締制御ﾌﾗｸﾞ=0 and 伝票制御ﾌﾗｸﾞ=0 and ﾏｽﾀ単価差異=1 の伝票がある場合、ボタン表示
    For xIdx = 0 To UBound(apListTbl, 2)
	    If CLng(apListTbl(P_CON_COL_KAIKAKESHIME_FLG, xIdx)) = 0 and _
	       CLng(apListTbl(P_CON_COL_DENPYOSEIGYO_FLG, xIdx)) = 0 and _
	       CLng(apListTbl(P_CON_COL_MST_TANKA_SAI, xIdx)) = 1 Then
		    xVisibleBtnCheckAll = "visible"
            Exit For
	    End If
    Next

%>
	<div id="divPageButtons">

		<table style="width:850px;">
		<tr>
			<td width="75%" class="cell_center">
				<table style="width:100%;">
				<tr>
					<td width="34%" class="cell_left" nowrap>
				        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll" class="img_button" alt="全選択" style="visibility:<%=xVisibleBtnCheckAll%>;" onclick="csChkChgVal(true);" />
				        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel" class="img_button" style="visibility:<%=xVisibleBtnCheckAll%>;" alt="全選択解除" onclick="csChkChgVal(false);" />
					</td>
					<td width="8%" class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td width="8%" class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td width="34%" class="cell_center" nowrap>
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
					<td width="8%" class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="afPageMove(this);" />
					</td>
					<td width="8%" class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="afPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>
			<td width="25%" class="cell_right">
				表示件数
				<select id="selMeisaiDispCnt" class="selNum3" onchange="afPageMove(this);">
				<%
				For xIdx = 0 To UBound(aparrDisplayCount)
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
<%
End Sub
%>

<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xDispShukkakbn
	Dim xDispDenpyoKbn
	Dim xDispTekiyoKbn
	Dim xDispBikoKbn
	Dim xDispHacchuSai
	Dim xKensakuInfo(2, 2)
	Dim xIdx
	Dim xIdx2
	Dim xFrameWidth
	
    '出荷確定
    Select Case xintShukka
    Case P_CON_KAKUTEI_KISAI
        xDispShukkakbn = "済"
    Case P_CON_KAKUTEI_MISAI
        xDispShukkakbn = "未"
    Case Else
        xDispShukkakbn = "全て"
    End Select

    '伝票区分
    Select Case xintDenpyo
    Case P_CON_DENPYO_HENPIN
        xDispDenpyoKbn = "返品分のみ"
    Case P_CON_DENPYO_SINKI
        xDispDenpyoKbn = "新規分のみ"
    Case Else
        xDispDenpyoKbn = "全て"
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
    
    '発注差異
    Select Case xintHacchu
    Case P_CON_HACCHU_ON
        xDispHacchuSai = "有"
    Case P_CON_HACCHU_OFF
        xDispHacchuSai = "無"
    Case Else
        xDispHacchuSai = "全て"
    End Select

    xKensakuInfo(xIdx, 0) = "発注差異"
    xKensakuInfo(xIdx, 1) = "："
    xKensakuInfo(xIdx, 2) = xDispHacchuSai
    
    If apstrWkComType <> CON_TENPO Then
        '店舗ログイン時以外
        xFrameWidth = "950px;"
    Else
        xFrameWidth = "800px;"
    End If
    
	%>
	
    <div id="divInfo" class="divKensakuFrame" style="height:auto; width:<%=xFrameWidth%> padding:10px;">
        <table width="100%">
        <colgroup>
			<col width="70px" />
			<col width="10px" />
			<col width="190px" />
		<%If apstrWkComType <> CON_TENPO Then %>
            <%'店舗ログイン時以外 %>
			<col width="50px" />
			<col width="10px" />
			<col width="200px" />
		<%End If %>
			<col width="80px" />
			<col width="10px" />
			<col width="200px" />
			<col width="60px" />
			<col width="10px" />
			<col width="30px" />
			<col />
        </colgroup>
         <%If apstrWkComType <> CON_TENPO Then %>
            <%'店舗ログイン時以外 %>
             <tr>
	            <td class="cell_left">出荷確定</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xDispShukkakbn %></td>
	            <td class="cell_left">業態名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrGyotaiNm %></td>
	            <td class="cell_left">部門名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrBumonNm %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 2) %></td>
            </tr>
            <tr>
                <td class="cell_left">伝票区分</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xDispDenpyoKbn %></td>
	            <td class="cell_left">地区名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrChikuNm %></td>
	            <td class="cell_left">仕入先名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrShiiresakiNm %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 2) %></td>
            </tr>
            <tr>
	            <td class="cell_left">仕入日</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left" ><%= xstrShiireDate_Jyoken %></td>
                <td class="cell_left">店舗名</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xstrTenpoNm %></td>
	            <td class="cell_left">配送ﾊﾟﾀｰﾝ名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrHaisoNm %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 2) %></td>
            </tr>
        <%Else %>
             <tr>
	            <td class="cell_left">出荷確定</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xDispShukkakbn %></td>
	            <td class="cell_left">部門名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrBumonNm %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 2) %></td>
            </tr>
            <tr>
                <td class="cell_left">伝票区分</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xDispDenpyoKbn %></td>
	            <td class="cell_left">仕入先名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrShiiresakiNm %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(1, 2) %></td>
            </tr>
            <tr>
	            <td class="cell_left">仕入年月日</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrShiireDate_Jyoken %></td>
	            <td class="cell_left">配送ﾊﾟﾀｰﾝ名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrHaisoNm %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(2, 2) %></td>
            </tr>
        <%End If %>
        </table>

		<%
		'ページ遷移用hidden項目 
		%>
		<input type="hidden" id="hidShukka"		    value="<%= xintShukka %>">          <!--出荷確定 -->
		<input type="hidden" id="hidDenpyo"		    value="<%= xintDenpyo %>">          <!--伝票区分 -->
		<input type="hidden" id="hidShiireDate"		value="<%= xstrShiireDate %>">      <!--仕入年月日 -->
		<input type="hidden" id="hidIzenflg"		value="<%= xIntIzenflg %>">         <!--"以前を含む"ﾌﾗｸﾞ -->
		<input type="hidden" id="hidGyotai"		    value="<%= xintGyotai %>">          <!--業態CD -->
		<input type="hidden" id="hidGyotaiNm"	    value="<%= xstrGyotaiNm %>">        <!--業態名称 -->
		<input type="hidden" id="hidChiku"		    value="<%= xintChiku %>">           <!--地区CD -->
		<input type="hidden" id="hidChikuNm"		value="<%= xstrChikuNm %>">         <!--地区名称 -->
		<input type="hidden" id="hidTenpo"		    value="<%= xintTenpoIdx %>">        <!--店舗INDEX -->
		<input type="hidden" id="hidBumon"		    value="<%= xintBumon %>">           <!--部門CD -->
		<input type="hidden" id="hidBumonNm"		value="<%= xstrBumonNm %>">         <!--部門名称 -->
		<input type="hidden" id="hidShiiresaki"		value="<%= xlngShiiresaki %>">      <!--仕入先CD -->
		<input type="hidden" id="hidShiiresakiNm"	value="<%= xstrShiiresakiNm %>">    <!--仕入先名称 -->
		<input type="hidden" id="hidHaiso"		    value="<%= xintHaiso %>">           <!--配送パターンCD -->
		<input type="hidden" id="hidHaisoNm"		value="<%= xstrHaisoNm %>">         <!--配送パターン名称 -->
        <input type="hidden" id="hidDenpyoFlg"      value="<%= xintDenpyoFlg %>">       <!--伝票番号検索指定 -->
		<input type="hidden" id="hidDenpyoBango_From"  	value="<%= xlngDenpyoNo_From %>">   <!--伝票番号(FROM) -->
		<input type="hidden" id="hidDenpyoBango_To" value="<%= xlngDenpyoNo_To %>">     <!--伝票番号(TO) -->
		<input type="hidden" id="hidDenpyoBango"  	value="<%= xstrDenpyoNo %>">        <!--伝票番号(範囲指定) -->
		<input type="hidden" id="hidTekiyo"		    value="<%= xintTekiyo %>">          <!--摘要 -->
		<input type="hidden" id="hidBiko"		    value="<%= xintBiko %>">            <!--備考 -->
		<input type="hidden" id="hidHacchu"		    value="<%= xintHacchu %>">          <!--発注差異 -->
		<input type="hidden" id="hidTekiyoKbn"		value="<%= xintTekiyoFlg %>">       <!--摘要非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidBikoKbn"		value="<%= xintBikoFlg %>">         <!--備考非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidKenpinTaishoCnt"   value="<%= xKenpinTaishoCnt %>"> <!--検品対象件数 -->
    	<input type="hidden" id="hidKitenDay"       value="<%= apstrKitenDay %>">
    	<input type="hidden" id="hidSysDate"        value="<%= apstrSysDate %>">
		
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
'*  更新履歴    : Rev.14.1.6 新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'*              : Rev.17.4.27  No.17_013 タイムアウト・内部エラー改善  by 西野
'************************************************************************
	Dim xIdx
	Dim xBGColor
    Dim xstrTekiyo
    Dim xstrHacchuSai
    
    Dim xDisabled
    Dim xCheckCnt
    Dim xChecked
    Dim xDenpyoNaiyo
%>
	<%
	Call asCreateHtml_Meisai_Search_Header()
	%>
	<div id="idDisplayMeisai" style="width:Auto;">

    <table class="tbl_radius tbl_shadow" style="border: 1px gray solid;">
	<!-- ヘッダ部 -->
    <tr>
        <td class="cell_header" align="center" nowrap>
			検品<br />指定
        </td>
        <td class="cell_header" align="center" nowrap>
    		発注<br />差異
        </td>
        <td class="cell_header" align="center" nowrap>
	        伝票起票
        </td>
        <%If xintTekiyoFlg = 1 Then %>
            <td class=" cell_header" align="center" nowrap>
	            摘要
            </td>
        <%End If %>
        <td class="cell_header" align="center" nowrap>
	        伝票番号
        </td>
        <td class="cell_header" align="center" nowrap>
            仕入金額
        </td>
        <td class="cell_header" align="center" nowrap>
            区分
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
	        発注日
        </td>
        <td class="cell_header" align="center" nowrap>
    		仕入先<BR />伝票番号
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
		xDisabled=""

		'背景色設定
		If CLng(apListTbl(P_CON_COL_SHUKKA_KAKUTEI_FLG, xIdx)) = 1 Then
			xBGColor = PURCHASE_TABLE_SYUKKA
		Else
			xBGColor = PURCHASE_TABLE_FIELD
		End If
		
		If CLng(apListTbl(P_CON_COL_KAIKAKEJIME_FLG, xIdx)) = 1 Then
		'買掛締済み
			xBGColor = PURCHASE_TABLE_KAIKAKE
		End If

		'押下不可判断(科目CDによる判定は削除。科目CD=0になり得ない為)
        xDenpyoNaiyo = "&nbsp;"
        If CLng(apListTbl(P_CON_COL_ZAIKOJIME_FLG_NO,xIdx)) = 1 Then
            xDenpyoNaiyo = P_CON_LABEL_ZAIKOJIME
            xDisabled="disabled"
        ElseIf CLng(apListTbl(P_CON_COL_ZAIKOJIME_FLG_NO,xIdx)) = 2 Then
            xDenpyoNaiyo = P_CON_LABEL_ZAIKOKANRI
            xDisabled="disabled"
        ElseIf CLng(apListTbl(P_CON_COL_KAIKAKEJIME_FLG,xIdx)) = 1 Then
            xDenpyoNaiyo = P_CON_LABEL_KAIKAKEJIME
            xDisabled="disabled"
        ElseIf CLng(apListTbl(P_CON_COL_DENPYO_SEIGYO_KBN,xIdx)) <> 0 Then
            xDenpyoNaiyo = P_CON_LABEL_DENPYO_SEIGYO
            xDisabled="disabled"
        End If

        'チェックON/OFF判断(検品ﾌﾗｸﾞが1ならチェックON)
		If CLng(apListTbl(P_CON_COL_KENPIN_FLG,xIdx)) = 1 Then
			xChecked = "checked"
			xCheckCnt = xCheckCnt + 1
		Else
			xChecked = ""
		End If

        '摘要の設定
        If CLng(apListTbl(P_CON_COL_TEKIYO, xIdx)) = 1 Then
            xstrTekiyo = "有"
        Else
            xstrTekiyo = "&nbsp;"
        End If

        '発注差異の設定
        If CLng(apListTbl(P_CON_COL_HACCHUSAI_FLG, xIdx)) >= 1 Then
            xstrHacchuSai = "有"
        Else
            xstrHacchuSai = "&nbsp;"
        End If
    %>
	    <tr bgcolor="<% = xBGColor %>">
			<!--検品指定-->
            <td class="cell_NoColor cell_center" nowrap>
                <%If xDisabled = "disabled" Then%>
			        <img src="<%=G_CON_IMG_BTN_CHK_DISABLED%>" valign="middle" class="point" onclick="afShowLayer('idChkDisabledDescription');"  id="idchkKenpin_<%=xIdx%>" name="chkKenpin">
                    <input type="hidden" name="hidKenpin" value="<%=apListTbl(P_CON_COL_DENPYO_NO, xIdx) %>">
                <%Else %>
                    <input type="checkbox" value="<%=apListTbl(P_CON_COL_DENPYO_NO, xIdx) %>" id="idchkKenpin_<%=xIdx%>" name="chkKenpin" <%=xChecked%> <%=xDisabled%> />
                <%End If %>
            </td>
			<!--発注差異-->
            <td class="cell_NoColor cell_center" nowrap>
                <%=xstrHacchuSai %>
            </td>
            <!-- 伝票起票 -->
            <td class="cell_NoColor cell_center" nowrap>
                <%= apListTbl(P_CON_COL_DENPYO_KIHYO, xIdx)%>
            </td>
        <%If xintTekiyoFlg = 1 Then %>
            <!-- 摘要 -->
            <td class="cell_NoColor cell_center" nowrap>
                <%= xstrTekiyo%>
            </td>
        <%End If %>
            <!-- 伝票番号 -->
            <td class="cell_NoColor cell_right" nowrap>
                <span class="forLinkText" onclick="asjSubmit('<%=apListTbl(P_CON_COL_DENPYO_NO, xIdx)%>');">
                    <%= apListTbl(P_CON_COL_DENPYO_NO, xIdx)%></span>
            </td>
            <!-- 仕入金額 -->
            <td class="cell_NoColor cell_right" nowrap>
                <%= FormatNumber(apListTbl(P_CON_COL_HACCHU_KINGAKU, xIdx), 0, -1, 0, -1)%>
            </td>
            <!-- 区分 -->
            <td class="cell_NoColor cell_center" nowrap>
                <%= apListTbl(P_CON_COL_DENPYO_KBN, xIdx)%>
            </td>
            <!-- 仕入日 -->
            <td class="cell_NoColor cell_right" nowrap>
                <%= Right(apListTbl(P_CON_COL_SHIIRE_DATE, xIdx), 5)%>
            </td>
            <!-- 店舗名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= apListTbl(P_CON_COL_TENPO_NAME, xIdx)%>
            </td>
            <!-- 部門名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= apListTbl(P_CON_COL_BUMON_NAME, xIdx)%>
            </td>
            <!-- 仕入先名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= apListTbl(P_CON_COL_SHIIRE_NAME, xIdx)%>
            </td>
            <!-- 配送ﾊﾟﾀｰﾝ名 -->
            <td class="cell_NoColor cell_left" nowrap>
               <%= apListTbl(P_CON_COL_HAISOU_NAME, xIdx)%>
            </td>
            <!-- 発注日 -->
            <td class="cell_NoColor cell_right" nowrap>
                <%= Right(apListTbl(P_CON_COL_HACCHU_DATE, xIdx), 5)%>
            </td>
            <!-- 仕入先伝票番号 -->
            <td class="cell_NoColor cell_right" nowrap>
                <%= apListTbl(P_CON_COL_SHIIRE_DENPYO_NO, xIdx)%>
            </td>
        <%If xintBikoFlg = 1 Then %>
            <!-- 備考 -->
            <td class="cell_NoColor cell_left" nowrap>
                 <%= apListTbl(P_CON_COL_BIKO, xIdx)%>
            </td>
        <%End If %>
            <!-- 発注日 -->
            <td class="cell_NoColor cell_left" nowrap>
                <%= xDenpyoNaiyo%>
            </td>
        </tr>
    <%Next %>
    </table>
    <table border="0" style="margin:5px;" cellspacing="0" cellpadding="0">
	    <tr height="10px">
	        <td width="15px" bgcolor="<%=PURCHASE_TABLE_KAIKAKE%>"></td>
	        <td><font color="red">買掛締済、在庫締済、伝票制御等により現在更新処理ができない伝票です</font></td>
	    </tr>
	    <tr height="10px">
	        <td width="15px" bgcolor="<%=PURCHASE_TABLE_FIELD%>"></td>
	        <td><font color="red">受注側で未出荷（出荷確定処理がされていない）の伝票です</font></td>
	    </tr>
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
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

		<table style="width:850px;">
		<colgroup>
			<col width="83%">
			<col width="17%">
		</colgroup>
		<tr>
			<td class="cell_center">
				<table style="width:100%;">
				<col width="26%">
				<col width="20%">
				<col width="6%">
				<col width="6%">
				<col width="30%">
				<col width="6%">
				<col width="6%">
				<tr>
					<td class="cell_left" nowrap>
				        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll" class="img_button" alt="全選択" onclick="asChgAllChk(this);" />
				        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel" class="img_button" alt="全選択解除" onclick="asChgAllChk(this);" />
					</td>
					<td class="cell_left" nowrap>
                        合計金額：<nobr><%=FormatNumber(xlngSumKingaku, 0, -1, 0, -1)%></nobr>
					</td>
					<td class="cell_center">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center">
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

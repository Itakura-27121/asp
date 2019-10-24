<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html_softmerit.asp -->

Const CON_COL_SHIIRE_DATE		    = 0		    '-- 仕入日
Const CON_COL_TENPO_CD 		        = 1		    '-- 店舗CD
Const CON_COL_TENPO_NAME  	        = 2		    '-- 店舗名称
Const CON_COL_SHIIRE_CD	            = 3	        '-- 仕入先CD
Const CON_COL_SHIIRE_NAME	        = 4		    '-- 仕入先略称
Const CON_COL_KENPIN_FLG 		    = 5		    '-- 検品ﾌﾗｸﾞ
Const CON_COL_BIKO 		            = 6	        '-- 備考
Const CON_COL_HACCHUSAI_FLG         = 7         '-- 発注差異ﾌﾗｸﾞ
Const CON_COL_SHUKKA_KAKUTEI_FLG    = 8         '-- 出荷確定ﾌﾗｸﾞ
Const CON_COL_KAIKAKEJIME_FLG       = 9         '-- 買掛締ﾌﾗｸﾞ
Const CON_COL_ZAIKOJIME_FLG         = 10        '-- 在庫締ﾌﾗｸﾞ
Const CON_COL_DENPYO_SEIGYO_KBN     = 11        '-- 伝票制御区分
Const CON_COL_HACCHUSHO_NO      	= 12		'-- 発注書兼納品書番号

Const CON_COL_MEISAI_COUNT  		= 13		'-- 明細行数
Const CON_COL_GOUKEI_KINGAKU  		= 14		'-- 合計金額

Const CON_COL_DENPYO_NO		        = 15	    '-- 伝票番号
Const CON_COL_KIGYO_SHOKUZAI_NAME   = 16        '-- 企業食材名称
Const CON_COL_KIKAKU                = 17        '-- 規格
Const CON_COL_SHIIRE_SURYO          = 18        '-- 仕入数量
Const CON_COL_SHIIRE_TANKA          = 19        '-- 仕入単価
Const CON_COL_SHIIRE_KINGAKU        = 20        '-- 仕入金額
Const CON_COL_TENPO_SHIIRE_TANKA    = 21        '-- 店舗仕入単価
Const CON_COL_TENPO_SHIIRE_KINGAKU  = 22        '-- 店舗仕入金額
Const CON_COL_TANKA_TANI            = 23        '-- 単価単位
Const CON_COL_SURYO                 = 24        '-- 入数
Const CON_COL_HACCHU_SURYO          = 25        '-- 発注数量
Const CON_COL_HACCHU_TANI           = 26        '-- 発注単位
Const CON_COL_TEIKYO_TIME_CODE      = 27        '-- 提供時間CD
Const CON_COL_TEIKYO_TIME           = 28        '-- 提供時間名称
Const CON_COL_MAKER                 = 29        '-- ﾒｰｶｰ
Const CON_COL_KIGYO_SHOKUZAI_CODE   = 30        '-- 企業食材CD
Const CON_COL_JISSHIBI              = 31        '-- 実施日
Const CON_COL_SHOKUSHU              = 32        '-- 食種
Const CON_COL_RYORI_NAME            = 33        '-- 料理名
Const CON_COL_TEKIYO                = 34        '-- 摘要
Const CON_COL_KENPIN_FLG_SUB_MF     = 35        '-- 検品ﾌﾗｸﾞ_ｻﾌﾞMF
Const CON_COL_FC_KUBUN              = 36        '-- FC区分
Const CON_COL_HACCHUBI              = 37        '-- 発注日
Const CON_COL_SYOUHIZEI_KUBUN       = 38        '-- 消費税区分
Const CON_COL_SYOUHIZEI_RATE        = 39        '-- 消費税率
Const CON_COL_GYO_NO                = 40        '-- 行番号
Const CON_COL_GOKEI_HASU_KUBUN      = 41        '-- 合計端数処理区分
Const CON_COL_GOKEI_HASU_KETA       = 42        '-- 合計端数桁数
Const CON_COL_SYOUHIZEI_HASU_KUBUN  = 43        '-- 消費税端数処理区分
Const CON_COL_SYOUHIZEI_HASU_KETA   = 44        '-- 消費税端数桁数
Const CON_COL_TENPO_GOUKEI_KINGAKU  = 45		'-- 店舗合計金額
Const CON_COL_DENPYO_KBN            = 46        '-- 伝票区分

Sub asCreateHtml_Meisai_Search_SoftMerit()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************

	'--------------------------------------------------
	' 検索条件表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Jyoken_SoftMerit()

	'--------------------------------------------------
	' 明細一覧表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Main_SoftMerit()



End Sub

Sub asCreateHtml_Meisai_Search_Jyoken_SoftMerit()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Jyoken()
'*  機能概要    : 検索条件表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xDispShukkakbn
	Dim xDispDenpyoKbn
	Dim xDispHacchuSai
    Dim xDispSuryoKbn
	Dim xKensakuInfo(2, 2)
	Dim xIdx
	Dim xIdx2
	Dim xFrameWidth
    Dim xIsanHacchushoList
    Dim xIsanDenpyoList
	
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

    xIdx = 1
    '数量表示
    Select Case xlngSuryoKubun
    Case P_CON_SURYO_KUBUN_HACCHU_TANI
        xDispSuryoKbn = "発注単位"
    Case Else
        xDispSuryoKbn = "単価単位"
    End Select

    xKensakuInfo(xIdx, 0) = "数量表示"
    xKensakuInfo(xIdx, 1) = "："
    xKensakuInfo(xIdx, 2) = xDispSuryoKbn
    
    If apstrWkComType <> CON_TENPO Then
        '店舗ログイン時以外
        xFrameWidth = "950px;"
    Else
        xFrameWidth = "800px;"
    End If

    For xIdx = 0 To xlngIsanCnt - 1
        If xIdx <> 0 Then
            xIsanHacchushoList = xIsanHacchushoList & ","
            xIsanDenpyoList = xIsanDenpyoList & ","
        End If
        If CLng(xarrIsanTbl(0, xIdx)) <> 0 Then
            xIsanHacchushoList = xIsanHacchushoList & CLng(xarrIsanTbl(0, xIdx))
        End If
        xIsanDenpyoList = xIsanDenpyoList & CLng(xarrIsanTbl(1, xIdx))
    Next    
	%>
	
    <div id="divInfo" class="divKensakuFrame" style="height:auto; width:<%=xFrameWidth%> padding:10px;">
        <table width="100%">

         <%If apstrWkComType <> CON_TENPO Then %>
            <%'店舗ログイン時以外 %>
             <tr>
	            <td class="cell_left" width="80px">出荷確定</td>
	            <td class="cell_left" width="10px">：</td>
		        <td class="cell_left" width="225px"><%= xDispShukkakbn %></td>
                <td class="cell_left" width="65px">業態名</td>
                <td class="cell_left" width="10px">：</td>
	            <td class="cell_left" width="200px"><%= xstrGyotaiNm %></td>
                <td class="cell_left" width="65px">店舗名</td>
                <td class="cell_left" width="10px">：</td>
	            <td class="cell_left" width="190px"><%= xstrTenpoNm %></td>
	            <td class="cell_left" width="80px">仕入先名</td>
	            <td class="cell_left" width="10px">：</td>
		        <td class="cell_left" width="170px"><%= xstrShiiresakiNm %></td>
            </tr>
            <tr>
                <td class="cell_left">伝票区分</td>
                <td class="cell_left">：</td>
	            <td class="cell_left"><%= xDispDenpyoKbn %></td>
                <td class="cell_left" >地区名</td>
                <td class="cell_left" >：</td>
	            <td class="cell_left" ><%= xstrChikuNm %></td>
	            <td class="cell_left">部門名</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left"><%= xstrBumonNm %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 0) %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 1) %></td>
                <td class="cell_left"><%=xKensakuInfo(0, 2) %></td>

            </tr>
            <tr>
	            <td class="cell_left">仕入日</td>
	            <td class="cell_left">：</td>
		        <td class="cell_left" colspan="7"><%= xstrShiireDate_Jyoken %></td>
                <% If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then %>
                    <td class="cell_left"><%=xKensakuInfo(1, 0) %></td>
                    <td class="cell_left"><%=xKensakuInfo(1, 1) %></td>
                    <td class="cell_left"><%=xKensakuInfo(1, 2) %></td>
                <% End If %>
            </tr>
        <%Else %>
             <tr>
	            <td class="cell_left" width="70px">出荷確定</td>
	            <td class="cell_left" width="10px">：</td>
		        <td class="cell_left" width="220px"><%= xDispShukkakbn %></td>
	            <td class="cell_left" width="80px">部門名</td>
	            <td class="cell_left" width="10px">：</td>
		        <td class="cell_left" width="200px"><%= xstrBumonNm %></td>
            </tr>
            <tr>
                <td class="cell_left" width="70px">伝票区分</td>
                <td class="cell_left" width="10px">：</td>
	            <td class="cell_left" width="220px"><%= xDispDenpyoKbn %></td>
	            <td class="cell_left" width="80px">仕入先名</td>
	            <td class="cell_left" width="10px">：</td>
		        <td class="cell_left" width="200px"><%= xstrShiiresakiNm %></td>
                <td class="cell_left" width="70px"><%=xKensakuInfo(0, 0) %></td>
                <td class="cell_left" width="10px"><%=xKensakuInfo(0, 1) %></td>
                <td class="cell_left" width="190px"><%=xKensakuInfo(0, 2) %></td>
            </tr>
            <tr>
	            <td class="cell_left" width="70px">仕入日</td>
	            <td class="cell_left" width="10px">：</td>
		        <td class="cell_left" width="220px"><%= xstrShiireDate_Jyoken %></td>
                <% If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then %>
                    <td class="cell_left"><%=xKensakuInfo(1, 0) %></td>
                    <td class="cell_left"><%=xKensakuInfo(1, 1) %></td>
                    <td class="cell_left"><%=xKensakuInfo(1, 2) %></td>
                <% End If %>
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
        <input type="hidden" id="hidSoftMeritFlg" value="<%= cfIIf(apblnSoftMeritFlg,P_CON_SOFT_MERIT_FLG_ON,P_CON_SOFT_MERIT_FLG_OFF) %>">
	    <input type="hidden" id="hidBikoKubun" value="<%= xlngBikoKubun %>"/>
        <input type="hidden" id="hidBikoText" value="<%= xstrBiko %>" />
        <input type="hidden" id="hidHyojiKubun" value="<%= xlngHyojiKubun %>"/>
        <input type="hidden" id="hidSuryoKubun" value="<%= xlngSuryoKubun %>"/>
        <input type="hidden" id="hidHacchushoNum"        value="<%= cfRequestToCStr("lngHacchushoNum") %>">
        <input type="hidden" id="hidIsanFlg" value="<%cwStr(cfIIf(apintResult = P_CON_MEISAI_ISAN_NG,1,0)) %>" />
        <input type="hidden" id="hidIsanHacchushoList"       value="<% cwStr(xIsanHacchushoList) %>" />
        <input type="hidden" id="hidIsanDenpyoList"       value="<% cwStr(xIsanDenpyoList) %>" />
    </div>
	<br>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Main_SoftMerit()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************
	Dim xIdx
    Dim xSubHeaderIdx
	Dim xBGColor
    Dim xstrTekiyo
    Dim xstrHacchuSai
    Dim xTenpoKingakuDispFlg
    
    Dim xDisabled
    Dim xCheckCnt
    Dim xChecked
    Dim xKenpinSubMFFlg
    Dim xCheckDisabled
    Dim xYear
    Dim xMonth
    Dim xDay

    xTenpoKingakuDispFlg = False
    
    If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
        For xIdx = 0 To ubound(apListTbl,2)
            If CLng(apListTbl(CON_COL_FC_KUBUN, xIdx)) = 1 Then
                xTenpoKingakuDispFlg = True
                Exit For
            End If
        Next
    End If
%>
	<%
	Call asCreateHtml_Meisai_Search_Header_SoftMerit()
	%>
	<div id="idDisplayMeisai" style="width:Auto;">
    <form id="frmMeisai" name="frmMeisai">
    <table class="tbl_radius tbl_shadow" style="border: 1px gray solid;">
	<!-- ヘッダ部 -->
    <tr>
        <td class="cell_header" align="center" nowrap>
			検品<br />指定
        </td>
        <% If xlngHyojiKubun = P_CON_HYOJI_KUBUN_HACCHUSHO_TANI Then %>
        <td class="cell_header" align="center" nowrap>
    		発注書兼<br />納品書No.
        </td>
        <td class="cell_header" align="center" nowrap>
    		発注<br />差異
        </td>
        <td class="cell_header" align="center" nowrap>
	        明細行数
        </td>
        <td class="cell_header" align="center" nowrap>
	        合計金額
        </td>
        <td class="cell_header" align="center" nowrap>
            店舗名
        </td>
        <td class="cell_header" align="center" nowrap>
            仕入先名
        </td>
        <td class="cell_header" align="center" nowrap>
	        仕入日
        </td>
        <td class="cell_header" align="center" nowrap>
	        備考
        </td>
        <% Else %>
        <td class="cell_header" align="center" nowrap>
    		伝票番号
        </td>
        <td class="cell_header" align="center" nowrap>
    		食材名称
        </td>
        <td class="cell_header" align="center" nowrap>
	        規格
        </td>
        <% If xlngSuryoKubun = P_CON_SURYO_KUBUN_TANKA_TANI Then %>
        <td class="cell_header" align="center" nowrap>
	        仕入数量
        </td>
        <td class="cell_header" align="center" nowrap>
            単価</br>単位
        </td>
        <% Else %>
        <td class="cell_header" align="center" nowrap>
	        発注数量
        </td>
        <td class="cell_header" align="center" nowrap>
            発注</br>単位
        </td>        
        <% End If %>
        <td class="cell_header" align="center" nowrap>
            単価
        </td>
        <td class="cell_header" align="center" nowrap>
	        金額
        </td>
        <% If apstrWkComType <> CON_TENPO And xTenpoKingakuDispFlg Then %>
        <td class="cell_header" align="center" nowrap>
	        店舗単価
        </td>
        <td class="cell_header" align="center" nowrap>
	        店舗金額
        </td>
        <% End If %>
        <td class="cell_header" align="center" nowrap>
	        入数
        </td>
        <% If xlngSuryoKubun = P_CON_SURYO_KUBUN_TANKA_TANI Then %>
        <td class="cell_header" align="center" nowrap>
	        発注数量
        </td>
        <td class="cell_header" align="center" nowrap>
	        発注<br />単位
        </td>
        <% Else %>
        <td class="cell_header" align="center" nowrap>
	        仕入数量
        </td>
        <td class="cell_header" align="center" nowrap>
	        単価<br />単位
        </td>
        <% End If %>
        <td class="cell_header" align="center" nowrap>
	        提供時間
        </td>
        <td class="cell_header" align="center" nowrap>
	        ﾒｰｶｰ
        </td>
        <td class="cell_header" align="center" nowrap>
	        食材ｺｰﾄﾞ
        </td>
        <td class="cell_header" align="center" nowrap>
	        実施日
        </td>
        <td class="cell_header" align="center" nowrap>
	        食種
        </td>
        <td class="cell_header" align="center" nowrap>
	        料理名
        </td>
        <td class="cell_header" align="center" nowrap>
	        摘要
        </td>

        <% End If %>
    </tr>

	<!-- データ部 -->
	<%
	xCheckCnt=0
    xSubHeaderIdx = 0
	For xIdx = 0 To ubound(apListTbl,2)
        'サブヘッダ部
        If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
            If xIdx = 0 Then
                Call asCreateHtml_Meisai_SubHeader_SoftMerit(xIdx, xSubHeaderIdx)
                xSubHeaderIdx = xSubHeaderIdx + 1
            Else
                If CCur(apListTbl(CON_COL_HACCHUSHO_NO, xIdx)) <> CCur(apListTbl(CON_COL_HACCHUSHO_NO, xIdx - 1)) _
                    Or apListTbl(CON_COL_SHIIRE_DATE, xIdx) <> apListTbl(CON_COL_SHIIRE_DATE, xIdx - 1) _
                    Or CLng(apListTbl(CON_COL_TENPO_CD, xIdx)) <> CLng(apListTbl(CON_COL_TENPO_CD, xIdx - 1)) _
                    Or CLng(apListTbl(CON_COL_SHIIRE_CD, xIdx)) <> CLng(apListTbl(CON_COL_SHIIRE_CD, xIdx - 1)) Then 
                    Call asCreateHtml_Meisai_SubHeader_SoftMerit(xIdx, xSubHeaderIdx)
                    xSubHeaderIdx = xSubHeaderIdx + 1
                ElseIf CCur(apListTbl(CON_COL_HACCHUSHO_NO, xIdx)) = 0 And CLng(apListTbl(CON_COL_DENPYO_NO, xIdx)) <> CLng(apListTbl(CON_COL_DENPYO_NO, xIdx - 1)) Then
                    Call asCreateHtml_Meisai_SubHeader_SoftMerit(xIdx, xSubHeaderIdx)
                    xSubHeaderIdx = xSubHeaderIdx + 1                    
                End If
            End If
        End If

		'買掛締、在庫締チェック 
		xDisabled=""

		'背景色設定
        If xlngHyojiKubun = P_CON_HYOJI_KUBUN_HACCHUSHO_TANI Then
		    If CLng(apListTbl(CON_COL_SHUKKA_KAKUTEI_FLG, xIdx)) = 1 Then
			    xBGColor = PURCHASE_TABLE_SYUKKA
		    Else
			    xBGColor = PURCHASE_TABLE_FIELD
		    End If
		
		    If CLng(apListTbl(CON_COL_KAIKAKEJIME_FLG, xIdx)) = 1 Then
		    '買掛締済み
			    xBGColor = PURCHASE_TABLE_KAIKAKE
		    End If
        Else
            xBGColor = PURCHASE_TABLE_FIELD
        End If 
		'押下不可判断(科目CDによる判定は削除。科目CD=0になり得ない為)
        If CLng(apListTbl(CON_COL_ZAIKOJIME_FLG,xIdx)) = 1 Then
            xDisabled="disabled"
        ElseIf CLng(apListTbl(CON_COL_ZAIKOJIME_FLG,xIdx)) = 2 Then
            xDisabled="disabled"
        ElseIf CLng(apListTbl(CON_COL_KAIKAKEJIME_FLG,xIdx)) = 1 Then
            xDisabled="disabled"
        ElseIf CLng(apListTbl(CON_COL_DENPYO_SEIGYO_KBN,xIdx)) <> 0 Then
            xDisabled="disabled"
        End If

        'チェックON/OFF判断(検品ﾌﾗｸﾞが1ならチェックON)
		If CLng(apListTbl(CON_COL_KENPIN_FLG,xIdx)) = 1 Then
			xChecked = "checked"
			xCheckCnt = xCheckCnt + 1
		Else
			xChecked = ""
		End If

        '摘要の設定
        If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
            If CLng(apListTbl(CON_COL_TEKIYO, xIdx)) = P_CON_TEKIYO_ON Then
                xstrTekiyo = "有"
            Else
                xstrTekiyo = ""
            End If
        End If

        '発注差異の設定
        If CLng(apListTbl(CON_COL_HACCHUSAI_FLG, xIdx)) >= 1 Then
            xstrHacchuSai = "有"
        Else
            xstrHacchuSai = ""
        End If

        '検品指定チェック活性制御
        If xlngHyojiKubun = P_CON_HYOJI_KUBUN_MEISAI_TANI Then
            xKenpinSubMFFlg = cfIIf(CLng(apListTbl(CON_COL_KENPIN_FLG_SUB_MF, xIdx))=1,True,False)
            If xKenpinSubMFFlg Then
                xCheckDisabled = "disabled"
            Else
                xCheckDisabled = ""
            End If
        End If

        If xlngHyojiKubun <> P_CON_HYOJI_KUBUN_HACCHUSHO_TANI Then
            If apListTbl(CON_COL_JISSHIBI, xIdx) <> "" Then
                xYear = cfYear(apListTbl(CON_COL_JISSHIBI, xIdx))
                xMonth = cfMonth(apListTbl(CON_COL_JISSHIBI, xIdx))
                xDay = cfDay(apListTbl(CON_COL_JISSHIBI, xIdx))
            Else
                xYear = cfYear(apstrSysDate)
                xMonth = cfMonth(apstrSysDate)
                xDay = cfDay(apstrSysDate)
            End If
        End If
    %>
        <% If xlngHyojiKubun = P_CON_HYOJI_KUBUN_HACCHUSHO_TANI Then %>
	    <tr bgcolor="<% = xBGColor %>">
			<!--検品指定-->
            <td class="cell_NoColor cell_center" nowrap>
                <%If xDisabled = "disabled" Then%>
			        <img src="<%=G_CON_IMG_BTN_CHK_DISABLED%>" valign="middle" class="point" onclick="afShowLayer('idChkDisabledDescription');" value="<%=apListTbl(CON_COL_HACCHUSHO_NO, xIdx) %>" id="idchkKenpin_<%=xIdx%>" name="chkKenpin">
                <%Else %>
                    <input type="checkbox" value="<%=apListTbl(CON_COL_HACCHUSHO_NO, xIdx) %>" id="idchkKenpin_<%=xIdx%>" name="chkKenpin" <%cwStr(xChecked)%> <%cwStr(xDisabled)%> />
                <%End If %>
                <input type="hidden" value="<% cwStr(apListTbl(CON_COL_DENPYO_NO, xIdx)) %>" id="hidDenpyoNum_<%cwStr(xIdx)%>" name="hidDenpyo"/>
            </td>
            <!--発注書兼納品書No.-->
            <td class="cell_NoColor cell_right" nowrap>
                <% If CCur(apListTbl(CON_COL_HACCHUSHO_NO,xIdx)) <> 0 Then %>
                <% cwStr(apListTbl(CON_COL_HACCHUSHO_NO,xIdx)) %>
                <% End If %>
            </td>
			<!--発注差異-->
            <td class="cell_NoColor cell_center" nowrap>
                <% cwStr(xstrHacchuSai) %>
            </td>
            <!-- 明細行数 -->
            <td class="cell_NoColor cell_right" nowrap>
                <% cwStr(apListTbl(CON_COL_MEISAI_COUNT, xIdx))%>
            </td>
            <!-- 合計金額 -->
            <td class="cell_NoColor cell_right" nowrap>
                <% cwStr(FormatNumber(apListTbl(CON_COL_GOUKEI_KINGAKU, xIdx), 0, -1, 0, -1))%>
            </td>
            <!-- 店舗名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <% cwStr(apListTbl(CON_COL_TENPO_NAME, xIdx))%>
            </td>
            <!-- 仕入先名 -->
            <td class="cell_NoColor cell_left" nowrap>
                <% cwStr(apListTbl(CON_COL_SHIIRE_NAME, xIdx))%>
            </td>
            <!-- 仕入日 -->
            <td class="cell_NoColor cell_center" nowrap>
                <% cwStr(Right(apListTbl(CON_COL_SHIIRE_DATE, xIdx), 5))%>
            </td>
            <!-- 備考 -->
            <td class="cell_NoColor cell_left" nowrap>
                <% cwStr(apListTbl(CON_COL_BIKO, xIdx))%>
            </td>
        </tr>
        <% Else %>
	    <tr bgcolor="<% = xBGColor %>">
			<!--検品指定-->
            <td class="cell_NoColor cell_center" nowrap>
                <%If xDisabled = "disabled" Then%>
			        <img src="<%=G_CON_IMG_BTN_CHK_DISABLED%>" valign="middle" class="point" onclick="afShowLayer('idChkDisabledDescription');" value="<%=apListTbl(CON_COL_DENPYO_NO, xIdx) %>" id="idchkKenpin_<%=xIdx%>" name="chkKenpin"/>
                <%Else %>
                    <input type="checkbox" value="<%=apListTbl(CON_COL_DENPYO_NO, xIdx) %>" id="idchkKenpin_<%=xIdx%>" name="chkKenpin" <%cwStr(xChecked & " " & xCheckDisabled)%> />
                <%End If %>
            </td>
            <!-- 伝票番号 -->
            <td class="cell_NoColor cell_center" nowrap>
                <% cwStr(Right(apListTbl(CON_COL_DENPYO_NO, xIdx), 5))%>
                <input type="hidden" id="hidDenpyoNum_<% cwStr(xIdx) %>" value="<%=apListTbl(CON_COL_DENPYO_NO,xIdx)%>"/>
                <input type="hidden" id="hidGyoNum_<% cwStr(xIdx) %>" value="<%=apListTbl(CON_COL_GYO_NO,xIdx)%>"/>
                <input type="hidden" id="hidSubHeaderIdx_<% cwStr(xIdx) %>" value="<%cwStr(xSubHeaderIdx - 1)%>"/>
                <input type="hidden" id="hidHacchubi_<% cwStr(xIdx) %>" value="<% cwStr(apListTbl(CON_COL_HACCHUBI, xIdx)) %>" />
                <input type="hidden" id="hidDenpyoKbn_<% cwStr(xIdx) %>" value="<% cwStr(apListTbl(CON_COL_DENPYO_KBN, xIdx)) %>" />
            </td>
            <!-- 食材名称 -->
            <td class="cell_NoColor cell_left" nowrap>
                <% cwStr(apListTbl(CON_COL_KIGYO_SHOKUZAI_NAME, xIdx))%>
            </td>
            <!-- 規格 -->
            <td class="cell_NoColor cell_left" nowrap>
                <% cwStr(apListTbl(CON_COL_KIKAKU, xIdx))%>
            </td>
            <% If xlngSuryoKubun = P_CON_SURYO_KUBUN_TANKA_TANI Then %>
                <!-- 仕入数量 -->
                <td class="cell_NoColor cell_right">
                    <% If xDisabled = "disabled" Or (CLng(apListTbl(CON_COL_KENPIN_FLG,xIdx)) = 1 And CLng(apListTbl(CON_COL_KENPIN_FLG_SUB_MF,xIdx)) = 1) Then%>
                        <span><% cwStr(FormatNumber(apListTbl(CON_COL_SHIIRE_SURYO, xIdx), 3, -1, 0, -1))%></span>
                        <input type="hidden" id="txtShiireSuryo_<% cwStr(xIdx) %>" name="txtShiireSuryo" class="txtNum11" maxlength="13" value="<% cwStr(FormatNumber(apListTbl(CON_COL_SHIIRE_SURYO, xIdx), 3, -1, 0, -1))%>"/>
                    <% Else %>
                        <input type="text" id="txtShiireSuryo_<% cwStr(xIdx) %>" name="txtShiireSuryo" class="txtNum11" maxlength="13" value="<% cwStr(FormatNumber(apListTbl(CON_COL_SHIIRE_SURYO, xIdx), 3, -1, 0, -1))%>" onblur="asCalculate(<%cwStr(xIdx)%>);"/>
                    <% End If %>
                    <input type="hidden" id="hidShiireSuryo_<% cwStr(xIdx) %>" name="hidShiireSuryo" value="<%=apListTbl(CON_COL_SHIIRE_SURYO,xIdx)%>"/>			<%'仕入数量%>
                </td>
                <!-- 単価単位 -->
                <td class="cell_NoColor cell_center" nowrap>
                    <% cwStr(apListTbl(CON_COL_TANKA_TANI, xIdx))%>
                </td>
            <% Else %>
                <!-- 発注数量 -->
                <td class="cell_NoColor cell_right">
                    <% If xDisabled = "disabled" Or (CLng(apListTbl(CON_COL_KENPIN_FLG,xIdx)) = 1 And CLng(apListTbl(CON_COL_KENPIN_FLG_SUB_MF,xIdx)) = 1) Then%>
                        <span><% cwStr(FormatNumber(apListTbl(CON_COL_HACCHU_SURYO, xIdx), 3, -1, 0, -1))%></span>
                        <input type="hidden" id="txtHacchuSuryo_<% cwStr(xIdx) %>" name="txtHacchuSuryo" class="txtNum11" maxlength="13" value="<% cwStr(FormatNumber(apListTbl(CON_COL_HACCHU_SURYO, xIdx), 3, -1, 0, -1))%>"/>
                    <% Else %>
                        <input type="text" id="txtHacchuSuryo_<% cwStr(xIdx) %>" name="txtHacchuSuryo" class="txtNum11" maxlength="13" value="<% cwStr(FormatNumber(apListTbl(CON_COL_HACCHU_SURYO, xIdx), 3, -1, 0, -1))%>" onblur="asCalculate(<%cwStr(xIdx)%>);"/>
                    <% End If %>
                   <input type="hidden" id="hidHacchuSuryo_<% cwStr(xIdx) %>" name="hidHacchuSuryo" value="<%=apListTbl(CON_COL_HACCHU_SURYO,xIdx)%>"/>			<%'発注数量%>
                </td>            
                <!-- 発注単位 -->
                <td class="cell_NoColor cell_center" nowrap>
                    <% cwStr(apListTbl(CON_COL_HACCHU_TANI, xIdx))%>
                </td>
            <% End If %>
            <% If apstrWkComType <> CON_TENPO Then %>
                <!-- 単価 -->
                <td class="cell_NoColor cell_right">
                    <% cwStr(FormatNumber(apListTbl(CON_COL_SHIIRE_TANKA, xIdx), 2, -1, 0, -1)) %>
                    <input type="hidden" name="hidTanka" value="<% cwStr(apListTbl(CON_COL_SHIIRE_TANKA, xIdx))%>"/>
                </td>
                <!-- 金額 -->
                <td class="cell_NoColor cell_right" nowrap>
                    <span  name="spanKingaku"><% cwStr(FormatNumber(apListTbl(CON_COL_SHIIRE_KINGAKU, xIdx), 0, -1, 0, -1)) %></span>
                    <input type="hidden" id="hidShiireKingaku_<% cwStr(xIdx) %>" name="hidShiireKingaku" value="<%=apListTbl(CON_COL_SHIIRE_KINGAKU,xIdx)%>"/>
                </td>
            <% Else %>
                <!-- 単価 -->
                <td class="cell_NoColor cell_right">
                    <% cwStr(FormatNumber(apListTbl(CON_COL_TENPO_SHIIRE_TANKA, xIdx), 2, -1, 0, -1)) %>
                    <input type="hidden" name="hidTanka" value="<% cwStr(apListTbl(CON_COL_SHIIRE_TANKA, xIdx))%>"/>
                </td>
                <!-- 金額 -->
                <td class="cell_NoColor cell_right" nowrap>
                    <span  name="spanTenpoKingaku"><% cwStr(FormatNumber(apListTbl(CON_COL_TENPO_SHIIRE_KINGAKU, xIdx), 0, -1, 0, -1)) %></span>
                    <input type="hidden" id="hidShiireKingaku_<% cwStr(xIdx) %>" name="hidShiireKingaku" value="<%=apListTbl(CON_COL_SHIIRE_KINGAKU,xIdx)%>"/>
                </td>
            <% End If %>
            <% If apstrWkComType <> CON_TENPO And CLng(apListTbl(CON_COL_FC_KUBUN, xIdx)) = 1 Then %>
                <!-- 店舗単価 -->
                <td class="cell_NoColor cell_right">
                    <% cwStr(FormatNumber(apListTbl(CON_COL_TENPO_SHIIRE_TANKA, xIdx), 2, -1, 0, -1)) %>
                    <input type="hidden" name="hidTenpoTanka" value="<% cwStr(apListTbl(CON_COL_TENPO_SHIIRE_TANKA, xIdx))%>"/>
                </td>
                <!-- 店舗金額 -->
                <td class="cell_NoColor cell_right" nowrap>
                    <span  name="spanTenpoKingaku"><% cwStr(FormatNumber(apListTbl(CON_COL_TENPO_SHIIRE_KINGAKU, xIdx), 0, -1, 0, -1)) %></span>
                    <input type="hidden" id="hidTenpoShiireKingaku_<% cwStr(xIdx) %>" name="hidTenpoShiireKingaku" value="<%=apListTbl(CON_COL_TENPO_SHIIRE_KINGAKU,xIdx)%>"/>
                </td>
            <% ElseIf apstrWkComType <> CON_TENPO And xTenpoKingakuDispFlg Then %>
                <!-- 店舗単価 -->
                <td class="cell_NoColor cell_right">
                    <input type="hidden" name="hidTenpoTanka" value="<% cwStr(apListTbl(CON_COL_TENPO_SHIIRE_TANKA, xIdx))%>"/>
                </td>
                <!-- 店舗金額 -->
                <td class="cell_NoColor cell_right" nowrap>
                    <span  name="spanTenpoKingaku" style="display:none;"><% cwStr(FormatNumber(apListTbl(CON_COL_TENPO_SHIIRE_KINGAKU, xIdx), 0, -1, 0, -1)) %></span>
                    <input type="hidden" id="hidTenpoShiireKingaku_<% cwStr(xIdx) %>" name="hidTenpoShiireKingaku" value="<%=apListTbl(CON_COL_TENPO_SHIIRE_KINGAKU,xIdx)%>"/>
                </td>                
            <% Else %>
                <input type="hidden" name="hidTenpoTanka" value="<% cwStr(apListTbl(CON_COL_TENPO_SHIIRE_TANKA, xIdx))%>"/>
                <input type="hidden" id="hidTenpoShiireKingaku_<% cwStr(xIdx) %>" name="hidTenpoShiireKingaku" value="<%=apListTbl(CON_COL_TENPO_SHIIRE_KINGAKU,xIdx)%>"/>
            <% End If %>
            
            <!-- 入数 -->
            <td class="cell_NoColor cell_right">
                <% cwStr(apListTbl(CON_COL_SURYO, xIdx)) %>
                <input type="hidden" name="hidSuryo" value="<% cwStr(apListTbl(CON_COL_SURYO, xIdx))%>"/>
            </td>
            <% If xlngSuryoKubun = P_CON_SURYO_KUBUN_TANKA_TANI Then %>
                <!-- 発注数量 -->
                <td class="cell_NoColor cell_right">
                    <span><% cwStr(FormatNumber(apListTbl(CON_COL_HACCHU_SURYO, xIdx), 3, -1, 0, -1)) %></span>
                    <input type="hidden" id="hidHacchuSuryo_<% cwStr(xIdx) %>" name="hidHacchuSuryo" value="<%=apListTbl(CON_COL_SHIIRE_SURYO,xIdx)%>"/>			<%'発注数量%>
                </td>            
                <!-- 発注単位 -->
                <td class="cell_NoColor cell_center" nowrap>
                    <% cwStr(apListTbl(CON_COL_HACCHU_TANI, xIdx))%>
                </td>
            <% Else %>
                <!-- 仕入数量 -->
                <td class="cell_NoColor cell_right">
                    <span id="spanShiireSuryo_<% cwStr(xIdx) %>"><% cwStr(FormatNumber(apListTbl(CON_COL_SHIIRE_SURYO, xIdx), 3, -1, 0, -1))%></span>
                    <input type="hidden" id="hidShiireSuryo_<% cwStr(xIdx) %>" name="hidShiireSuryo" value="<%=apListTbl(CON_COL_SHIIRE_SURYO,xIdx)%>"/>			<%'仕入数量%>
                </td>
                <!-- 単価単位 -->
                <td class="cell_NoColor cell_center" nowrap>
                    <% cwStr(apListTbl(CON_COL_TANKA_TANI, xIdx))%>
                </td>
            <% End If %>
            <% If apListTbl(CON_COL_HACCHUBI, xIdx) = "" And Not xDisabled = "disabled" And CLng(apListTbl(CON_COL_KENPIN_FLG_SUB_MF,xIdx)) = 0 Then %>
            <!-- 提供時間 -->
            <td class="cell_NoColor cell_center" nowrap>
				<select id="selTeikyoJikanCd_<% cwStr(xIdx) %>" name="selTeikyoJikanCd_<% cwStr(xIdx) %>" class="selNum8">
				<% Call csMakeTblList3(xTeikyoJikanTbl, xTeikyoJikanCnt, 0, 1, apListTbl(CON_COL_TEIKYO_TIME_CODE, xIdx), 0, "無し") %>
  				</select>
            </td>
            <% Else %>
            <!-- 提供時間 -->
            <td class="cell_NoColor cell_center" nowrap>
                <% If apListTbl(CON_COL_TEIKYO_TIME, xIdx) <> "" Then %>
                    <% cwStr(apListTbl(CON_COL_TEIKYO_TIME, xIdx)) %>
                <% Else %>
                    無し
                <% End If %>
                <input type="hidden" id="selTeikyoJikanCd_<% cwStr(xIdx) %>" name="selTeikyoJikanCd_<% cwStr(xIdx) %>" value="<% cwStr(apListTbl(CON_COL_TEIKYO_TIME_CODE, xIdx)) %>"/>
            </td>
            <% End If %>
            <!-- ﾒｰｶｰ -->
            <td class="cell_NoColor cell_left">
                <% cwStr(apListTbl(CON_COL_MAKER, xIdx)) %>
            </td>
            <!-- 食材ｺｰﾄﾞ -->
            <td class="cell_NoColor cell_left">
                <% cwStr(apListTbl(CON_COL_KIGYO_SHOKUZAI_CODE, xIdx)) %>
            </td>
            <% If apListTbl(CON_COL_HACCHUBI, xIdx) = "" And Not xDisabled = "disabled" And CLng(apListTbl(CON_COL_KENPIN_FLG_SUB_MF,xIdx)) = 0 Then %>
                <!-- 実施日 -->
                <td class="cell_NoColor cell_left" nowrap>
                    <span id="txtJisshibi_<% cwStr(xIdx) %>"><% cwStr(Right(apListTbl(CON_COL_JISSHIBI, xIdx),5)) %></span>
                    <input type="hidden" id="hidJisshibi_<% cwStr(xIdx) %>" value="<% cwStr(apListTbl(CON_COL_JISSHIBI, xIdx)) %>"/>
				    <select id="idSelYear_<% cwStr(xIdx) %>" name="selYear_<% cwStr(xIdx) %>" onchange="afGetJisshibi(<% cwStr(xIdx) %>)" style="display:none;">
				        <% Call csMakeNumberListStep(xYear - 1, xYear + 1, 1, 4, Cstr(xYear), "", false) %>
				    </select>
				    <select id="idSelMonth_<% cwStr(xIdx) %>" name="selMonth_<% cwStr(xIdx) %>" onchange="afGetJisshibi(<% cwStr(xIdx) %>)" style="display:none;">
					    <% Call csMakeNumberListStep(1, 12, 1, 2, cfZeroFmt(xMonth, 2),"", false) %>
				    </select>
				    <select id="idSelDay_<% cwStr(xIdx) %>" name="selDay_<% cwStr(xIdx) %>" onchange="afGetJisshibi(<% cwStr(xIdx) %>)" style="display:none;">
					    <% Call csMakeNumberListStep(1, 31, 1, 2, cfZeroFmt(xDay, 2), "", false) %>
				    </select>
				    <img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender" alt="カレンダーを表示します"
					    onclick="afGetIdx(<% cwStr(xIdx) %>);csSetCalender('idSelYear_<% cwStr(xIdx) %>','idSelMonth_<% cwStr(xIdx) %>','idSelDay_<% cwStr(xIdx) %>','実施日','',afGetJisshibi,'','',100 + 28 * (<% cwStr(xIdx) %> + 1),100);">
                </td>
                <!-- 食種 -->
                <td class="cell_NoColor cell_left">
                    <input type="text" id="txtShokushu_<% cwStr(xIdx) %>" name="txtShokushu" maxlength="30" value="<% cwStr(apListTbl(CON_COL_SHOKUSHU, xIdx)) %>"/>
                </td>
                <!-- 料理名 -->
                <td class="cell_NoColor cell_left">
                    <input type="text" id="txtRyori_<% cwStr(xIdx) %>" name="txtRyori" maxlength="60" value="<% cwStr(apListTbl(CON_COL_RYORI_NAME, xIdx)) %>"/>
                </td>
            <% Else %>
                <!-- 実施日 -->
                <td class="cell_NoColor cell_left">
                    <% cwStr(Right(apListTbl(CON_COL_JISSHIBI, xIdx),5)) %>
                    <input type="hidden" id="hidJisshibi_<% cwStr(xIdx) %>" value="<% cwStr(apListTbl(CON_COL_JISSHIBI, xIdx)) %>"/>
                </td>
                <!-- 食種 -->
                <td class="cell_NoColor cell_left">
                    <% cwStr(apListTbl(CON_COL_SHOKUSHU, xIdx)) %>
                    <input type="hidden" id="txtShokushu_<% cwStr(xIdx) %>" name="txtShokushu" maxlength="30" value="<% cwStr(apListTbl(CON_COL_SHOKUSHU, xIdx)) %>"/>
                </td>
                <!-- 料理名 -->
                <td class="cell_NoColor cell_left">
                    <% cwStr(apListTbl(CON_COL_RYORI_NAME, xIdx)) %>
                    <input type="hidden" id="txtRyori_<% cwStr(xIdx) %>" name="txtRyori" maxlength="60" value="<% cwStr(apListTbl(CON_COL_RYORI_NAME, xIdx)) %>"/>
                </td>
            <% End If %>
            <!-- 摘要 -->
            <td class="cell_NoColor cell_center">
                <% cwStr(xstrTekiyo) %>
            </td>
        </tr>


        <%End If %>

    <%Next %>
    </table>
    <table border="0" style="margin:5px;" cellspacing="0" cellpadding="0">
	    <tr height="10px">
	        <td width="15px" bgcolor="<%=PURCHASE_TABLE_KAIKAKE%>"></td>
	        <td><span style="color:red;">買掛締済、在庫締済、伝票制御等により現在更新処理ができない伝票です</span></td>
	    </tr>
	    <tr height="10px">
	        <td width="15px" bgcolor="<%=PURCHASE_TABLE_FIELD%>"></td>
	        <td><span style="color:red;">受注側で未出荷（出荷確定処理がされていない）の伝票です</span></td>
	    </tr>
    </table>
	    <input type="hidden"  name="hidGoukeiKeta" 					value="<%cwStr(CON_COL_GOKEI_HASU_KUBUN)%>">		<%'合計端数桁%>
	    <input type="hidden"  name="hidGoukeiKubun" 				value="<%cwStr(CON_COL_GOKEI_HASU_KETA)%>">		    <%'合計端数処理区分%>
	    <input type="hidden"  name="hidSyouhizeiKeta" 				value="<%cwStr(CON_COL_SYOUHIZEI_HASU_KUBUN)%>">	<%'消費税端数桁%>
	    <input type="hidden"  name="hidSyouhizeiKubun" 				value="<%cwStr(CON_COL_SYOUHIZEI_HASU_KETA)%>">	    <%'消費税端数処理区分%>
        <input type="hidden" id="hidMeisaiCount" value="<% cwStr(xIdx) %>" />
        <input type="hidden" id="hidIdx" />
    </form>
    </div>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Header_SoftMerit()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Header()
'*  機能概要    : 明細ヘッダ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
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
		<tr>
			<td class="cell_center" width="83%">
				<table style="width:100%;">
				<tr>
					<td class="cell_left" width="26%" nowrap>
				        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll" class="img_button" alt="全選択" onclick="asChgAllChk(this);" />
				        <img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel" class="img_button" alt="全選択解除" onclick="asChgAllChk(this);" />
					</td>
					<td class="cell_left" width="20%" nowrap>
                        合計金額：<nobr><span id="spanGoukeiKingaku"><%cwStr(FormatNumber(xlngSumKingaku, 0, -1, 0, -1))%></span></nobr>
                        <input type="hidden" id="hidGoukeiKingaku" value="<% cwStr(xlngSumKingaku) %>"/>
					</td>
					<td class="cell_center" width="6%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center" width="6%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center" width="30%" nowrap>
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
					<td class="cell_center" width="6%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
							onclick="afPageMove(this);" />
					</td>
					<td class="cell_center" width="6%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
							onclick="afPageMove(this);" />
					</td>			
				</tr>
				</table>
			</td>
			<td class="cell_right" width="17%">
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

Sub asCreateHtml_Meisai_SubHeader_SoftMerit(ByVal vIdx, ByVal vSubHeaderIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_SubHeader_SoftMerit()
'*  機能概要    : 明細ヘッダ部
'*  引数        : vIdx：Index
'*  備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************
%>

	<!-- サブヘッダ部 -->
    <tr bgcolor="<% = PURCHASE_TABLE_SYUKKA %>">
        <td class="cell_NoColor cell_left" colspan="20" nowrap>
            <span style="width:80px;">No.<% cwStr(cfIIf(CCur(apListTbl(CON_COL_HACCHUSHO_NO, vIdx)) <> 0 ,apListTbl(CON_COL_HACCHUSHO_NO, vIdx), "")) %></span>
            <span style="width:80px;">明細行数：<% cwStr(apListTbl(CON_COL_MEISAI_COUNT, vIdx)) %></span>
            <span style="width:120px;" id="spanSubHeaderGoukeiKingaku_<% cwStr(vSubHeaderIdx) %>">
                <% If apstrWkComType <> CON_TENPO Then %>
                合計金額：<% cwStr(FormatNumber(apListTbl(CON_COL_GOUKEI_KINGAKU, vIdx), 0, -1, 0, -1)) %>
                <% End If %>
            </span>
            <span style="width:160px;" id="spanSubHeaderTenpoGoukeiKingaku_<% cwStr(vSubHeaderIdx) %>">
                <% If CLng(apListTbl(CON_COL_FC_KUBUN, vIdx)) = 1 Or apstrWkComType = CON_TENPO Then %>
                    <% If apstrWkComType = CON_TENPO Then %>
                        合計金額：<% cwStr(FormatNumber(apListTbl(CON_COL_TENPO_GOUKEI_KINGAKU, vIdx), 0, -1, 0, -1)) %>
                    <% Else %>
                        店舗合計金額：<% cwStr(FormatNumber(apListTbl(CON_COL_TENPO_GOUKEI_KINGAKU, vIdx), 0, -1, 0, -1)) %>
                    <% End If %>
                <% End If %>
            </span>
            <span style="width:120px;">仕入先：<% cwStr(apListTbl(CON_COL_SHIIRE_NAME, vIdx)) %></span>
            <span style="width:120px;">仕入日：<% cwStr(Right(apListTbl(CON_COL_SHIIRE_DATE, vIdx),5)) %></span>
            <span style="width:120px;">店舗名：<% cwStr(apListTbl(CON_COL_TENPO_NAME, vIdx)) %></span>
            <input type="hidden" id="hidSubHeaderGoukeiKingaku_<%cwStr(vSubHeaderIdx)%>" value="<% cwStr(apListTbl(CON_COL_GOUKEI_KINGAKU, vIdx)) %>"/>
            <input type="hidden" id="hidSubHeaderTenpoGoukeiKingaku_<%cwStr(vSubHeaderIdx)%>" value="<% cwStr(apListTbl(CON_COL_TENPO_GOUKEI_KINGAKU, vIdx)) %>"/>
            <input type="hidden" id="hidSubHeaderTenpoKubun_<%cwStr(vSubHeaderIdx)%>" value="<% cwStr(apListTbl(CON_COL_FC_KUBUN, vIdx)) %>"/>
            <% If apListTbl(CON_COL_BIKO, vIdx) <> "" Then %>
                <span style="width:120px;">備考：<% cwStr(apListTbl(CON_COL_BIKO, vIdx)) %></span>
            <% End If %>
        </td>
    </tr>    

<%
End Sub
%>

<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Tablet()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する(ﾀﾌﾞﾚｯﾄ用)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************

	'--------------------------------------------------
	' 明細一覧表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Main_SmartPhone()


End Sub

Sub asCreateHtml_Meisai_Search_Main_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main_SmartPhone()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 by 森川
'************************************************************************
	Dim xIdx

    Dim xBackKigyoCd
    Dim xBackTenpoCd
    Dim xBackBumonCd
    Dim xBackShiireCd
	
	Dim xstrKenpinKbn
    Dim xstrBiko
    Dim xstrTekiyo
    Dim xstrHacchuSai

%>
	<div id="idDisplayMeisai" class="denMeisaiBody" align="center" style="margin-bottom:50px;">

    <% 
    xBackKigyoCd  = ""
	xBackTenpoCd  = ""
	xBackBumonCd  = ""
	xBackShiireCd = ""
    
	For xIdx = 0 To ubound(apListTbl,2)
    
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
        If CLng(apListTbl(P_CON_COL_TEKIYO, xIdx)) = 1 and CLng(xintTekiyoFlg) = 1 Then
            xstrTekiyo = "摘要有"
        Else
            xstrTekiyo = "&nbsp;"
        End If

        '発注差異の設定
        If CLng(apListTbl(P_CON_COL_HACCHUSAI, xIdx)) >= 1 Then
            xstrHacchuSai = "発注差異有"
        Else
            xstrHacchuSai = "&nbsp;"
        End If
    
        '<!--店舗名出力-->
        If CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) <> xBackKigyoCd or _
           CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd and _
           apstrWkComType <> CON_TENPO Then
        '前レコードと企業CDが異なる or 店舗CDが異なる And 本部ﾛｸﾞｵﾝ時、店舗名表示
            If xIdx <> 0 Then
                '先頭レコードではない場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblTenpo " width="100%">
                <tr><td>店舗名：<%=apListTbl(P_CON_COL_TENPO_NAME, xIdx)%></td></tr>
            </table>
        <%End If %>

        <!--部門名出力-->
        <%If (CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) <> xBackKigyoCd or _
              CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd or _
              CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> xBackBumonCd) and _
              (CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> "0") Then 
              '(前レコードと企業CDが異なる or 店舗CDが異なる Or 前レコードと部門CDが異なる) And 部門が存在する時%>
            <%If xIdx <> 0 And _
                CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = xBackKigyoCd and _
                Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = xBackTenpoCd Then
                '先頭レコードではなく、前レコード現レコードの店舗CDが同一の場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblBumon " width="100%">
                <tr><td>部門名：<%=apListTbl(P_CON_COL_BUMON_NAME, xIdx)%></td></tr>
            </table>
        <%End If %>

        <!--仕入先名出力-->
		<%If CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) <> xBackKigyoCd or _
		     CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd or _
		     CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> xBackBumonCd or _
		     Cstr(apListTbl(P_CON_COL_SHIIRE_CD, xIdx)) <> xBackShiireCd Then
		    '前レコードと企業CDが異なる Or 店舗CDが異なる Or 部門CDが異なる Or 仕入先CDが異なる時%>
			<%If xIdx <> 0 And _
			     CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = xBackKigyoCd and _
			     Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = xBackTenpoCd And _
			     Cstr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) = xBackBumonCd Then
                '先頭レコードではなく、前レコード現レコードの企業CD・店舗CD・部門CDが同一の場合、テーブルを区切る%>
    			</table>
			<%End If%>
			<table align="center" class="tbl_radius tbl_shadow tbl_border tblShiire" width="100%">
            <tr class="trShiire">
                <td style="padding-left:10px;">仕入先名：<%=apListTbl(P_CON_COL_SHIIRE_NAME, xIdx)%></td>
            </tr>
		<%End If%>

            <tr class="trNormal">
                <td>
                    <table width="100%" class="tblDenpyo">
                    <tr height="20px">
                    <%If xintBikoFlg = 1 Then
                        '備考を表示する場合 %>
                        <td width="35px" rowspan="2">
                            <button class="disabledSwitchBtn" onclick="disabledSwitch(<%=xIdx + 1%>);" id="btnYajirushi_<%=xIdx + 1%>" name="btnYajirushi_<%=xIdx + 1%>">
                            <font id="fontYajirushi_<%=xIdx + 1%>" class="disabledSwitchFont">▼</font>
                            </button>
                        </td>
					<%Else
					  '備考を表示しない%>
                        <td width="10px" rowspan="2">
                        </td>
					<%End If%>
                        <td colspan="2">
                            <table width="100%">
                                <tr><td class="tdDenInfoHeader" align="left">伝票番号</td></tr>
                                <tr><td class="tdDenInfoField"  align="left"><%=apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%></td></tr>
                            </table>
                        </td>
                        <td align="center" width="70px">
                        <%If xstrHacchuSai <> "&nbsp;" And xstrTekiyo <> "&nbsp;" Then%>
                            <%'発注差異・摘要ともに設定があれば改行して表示 %>
                            <font class="fontSmall"><%=xstrHacchuSai%><br><%=xstrTekiyo%></font>
                        <%Else%>
                            <font class="fontSmall"><%=xstrHacchuSai%><%=xstrTekiyo%></font>
                        <%End If%>
                        </td>
                        <td width="80px">
                            <input type="button" class="btnDenpyou" value="伝票表示" onclick="asjSubmit('<%=apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%>','<%=apListTbl(P_CON_COL_KIGYO_CD, xIdx)%>');" id="btnMDenpyo" name="btnMDenpyo">
                        </td>
                    </tr>
                    <tr height="20px">
                        <td align="center">
                            <font class="fontSmall"><%=apListTbl(P_CON_COL_DENPYO_KIHYO, xIdx)%></font>
                        </td>
                        <td width="60px">
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">自動</td></tr>
                                <tr><td class="tdDenInfoField"  align="center"><%=xstrKenpinKbn%></td></tr>
                            </table>
                        </td>
                        <td width="50px">
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">仕入日</td></tr>
                                <tr><td class="tdDenInfoField"  align="center"><%=Right(apListTbl(P_CON_COL_SHIIRE_DATE, xIdx), 5)%></td></tr>
                            </table>
                        </td>
                        <td>
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">仕入金額</td></tr>
                                <tr><td class="tdDenInfoField"  align="right"><%=cfCommaEditing(apListTbl(P_CON_COL_SHIIRE_KINGAKU, xIdx), 0)%></td></tr>
                            </table>
                        </td>
                    </tr>
                    <tr>
                        <td colspan="2">
                            <table width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">配送ﾊﾟﾀｰﾝ名</td></tr>
                            </table>
                        </td>
                        <td colspan="3">
                            <table width="100%">
                                <tr><td class="tdDenInfoField"  align="left"><%=apListTbl(P_CON_COL_HAISOU_NAME, xIdx)%></td></tr>
                            </table>
                        </td>
                    </tr>
                    <tr>
                        <td colspan="5">
                        <%If xintBikoFlg = 1 Then
                          '備考を表示する%>
                            <div id="divDenpyou_<%=xIdx + 1%>" style="display:none;">
                            <table width="100%">
                            <tr>
                                <td><hr size="1"/></td>
                            </tr>
                            <tr>
                                <td>
                                    <table align="right" width="100%">
                                        <tr><td class="tdDenInfoHeader" align="left">備考</td></tr>
                                        <tr><td class="tdDenInfoField"  align="left"><%=xstrBiko%></td></tr>
                                    </table>
                                </td>
                            </tr>
                            </table>
                            </div>
						<%End If%>
                        </td>
                    </tr>
                    </table>
                </td>
            </tr>
	<%	xBackKigyoCd  = CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx))
	    xBackTenpoCd  = Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx))
		xBackBumonCd  = Cstr(apListTbl(P_CON_COL_BUMON_CD, xIdx))
		xBackShiireCd = Cstr(apListTbl(P_CON_COL_SHIIRE_CD, xIdx))
	Next
	%>
	<input type="hidden" id="hidOpenedIndex"    value="" />     <!--開いている明細のIndex -->
    </table>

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
	<input type="hidden" id="hidTekiyo"		    value="<%= xintTekiyo %>">          <!--摘要 -->
	<input type="hidden" id="hidBiko"		    value="<%= xintBiko %>">            <!--備考 -->
	<input type="hidden" id="hidHacchu"		    value="<%= xintHacchu %>">          <!--発注差異 -->
	<input type="hidden" id="hidDenpyo"		    value="<%= xintDenpyo %>">          <!--伝票起票 -->
	<input type="hidden" id="hidKingakuKbn"		value="<%= xintKingakuFlg %>">      <!--金額表示区分非表示ﾌﾗｸﾞ -->
	<input type="hidden" id="hidTekiyoKbn"		value="<%= xintTekiyoFlg %>">       <!--摘要非表示ﾌﾗｸﾞ -->
	<input type="hidden" id="hidBikoKbn"		value="<%= xintBikoFlg %>">         <!--備考非表示ﾌﾗｸﾞ -->
	<input type="hidden" id="hidKitenDay"       value="<%= apstrKitenDay %>">

    </div>

	<%
	Call asCreateHtml_Meisai_Search_Hooter()
	%>

<%
End Sub


Sub asCreateHtml_Meisai_Search_Hooter()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Hooter()
'*  機能概要    : 明細フッタ部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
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
		xVisibleBtnPrev = "<input type='button' value='前のデータ' id='imgPagePrev' class='btnPageChange btnPageChangeColor' onclick='afPageMove(this);'>"
	Else
		xVisibleBtnPrev = ""
	End If
	If xPage < xPageMax Then
		xVisibleBtnNext = "<input type='button' value='次のデータ' id='imgPageNext' class='btnPageChange btnPageChangeColor' onclick='afPageMove(this);'>"
	Else
		xVisibleBtnNext = ""
	End If

%>
	<div id="footer">

		<table style="width:100%;">
		<tr>
			<td style="width:5px;">
			</td>
            <td align="left" style="width:160px;"><%=xVisibleBtnPrev%>&nbsp;
			</td>
			<td nowrap align="center" style="width:50px;">
			<font size="4pt" color="white"><%=xPage%> / <%=xPageMax%></font>
			</td>
		    <td align="right" style="width:160px;">&nbsp;<%=xVisibleBtnNext%>
		    </td>
		    <td width="5px">
		    </td>
		</tr>
		</table>

		<%'ページ遷移用hidden項目 %>
		<input type="hidden" id="hidPageMax"		value="<%= xPageMax %>">
		<input type="hidden" id="hidMeisaiAllCnt"	value="<%= apintMeisaiAllCnt %>">
        <input type="hidden" id="hidRcdNumber"      value="<%= apintRcdNumber %>" >
		<input type="hidden" id="selMeisaiDispCnt"  value="<%=aplngMeisaiDispCnt%>" >
		<input type="hidden" id="selPage"           value="<%=xPage%>" >
	</div>
<%
End Sub
%>

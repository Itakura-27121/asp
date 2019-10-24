<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Tablet()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する(ﾀﾌﾞﾚｯﾄ用)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'*              : Rev.16.5.19 No.16_007 ホンダ開発(スマホの返品伝票表示不具合対応)  by 福岡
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
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発(スマホの返品伝票表示不具合対応)  by 福岡
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xIdx
	Dim xBGColor

    Dim xBackTenpoCd
    Dim xBackBumonCd
    Dim xBackShiireCd
	
    Dim xstrBiko
    Dim xstrTekiyo
    Dim xstrHacchuSai
    Dim xHenpin			'返品Text

    Dim xDisabled
    Dim xChkDisabled
    Dim xCheckCnt
    Dim xChecked
    Dim xDenpyoNaiyo
    Dim xDenpyoKbn

%>
	<div id="idDisplayMeisai" class="denMeisaiBody" align="center" style="margin-bottom:50px;">

		<%If CLng(Request("intDataButtonFlg")) = 1 Then %>		
		<table align="center" width="100%" style="margin-top:10px;">
		<tr>		
			<td  align="right" valign="top">
				<input type="button" class="btnDataOutput_S" value="データ出力" onclick="asExeDataOutput(this);" style="width:120px;" id="idCmdDataOutput" name="CmdDataOutput">
			</td>
		</tr>
		</table>
		<%End If %>
    <table align="center" width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px;">
    <tr>
        <td align="left"  class="cell_header" style="height:35px;width:100px;">伝票合計金額</td>
        <td align="right" class="cell_field"  style="height:35px;width:*;"><%=FormatNumber(xlngSumKingaku, 0, -1 , 0, -1)%></td>
    </tr>
    </table>
    
    <table align="center" width="100%" style="margin-top:10px;">
    <tr>
        <td align="left" width="70px">
            <input type="button" value="全選択" style="width:80px; height:30px;" onclick="asChgAllChk(this);" / id="imgSelectAll" name="btnAllChk">
        </td>
        <td align="left">
            <input type="button" value="全選択解除" style="width:110px; height:30px;padding:0px;" onclick="asChgAllChk(this);" / id="imgSelectAllCancel" name="btnAllCancel">
        </td>
    </tr>
    </table>

    <% 
	xBackTenpoCd  = ""
	xBackBumonCd  = ""
	xBackShiireCd = ""
    
	For xIdx = 0 To ubound(apListTbl,2)
		'初期化
		xDisabled = ""
		xChecked  = ""
		xChkDisabled = ""

		'背景色設定
		If CLng(apListTbl(P_CON_COL_SHUKKA_KAKUTEI_FLG, xIdx)) = 1 Then
			xBGColor = "trNormal"
			xDenpyoKbn = ""
		Else
			xBGColor = "trNoShukka"
			xDenpyoKbn = "未出荷"
		End If
		
		If CLng(apListTbl(P_CON_COL_KAIKAKEJIME_FLG, xIdx)) = 1 Then
		'買掛締済み
			xBGColor = "trShime"
			xDenpyoKbn = "買掛締済"
		End If

		'押下不可判断(科目CDによる判定は削除。科目CD=0になり得ない為)
        xDenpyoNaiyo = "&nbsp;"
        If CLng(apListTbl(P_CON_COL_ZAIKOJIME_FLG_NO,xIdx)) = 1 Then
            xDenpyoNaiyo = P_CON_LABEL_ZAIKOJIME
			xDisabled="disabled"
			xChkDisabled = "ChkDisabled"
        ElseIf CLng(apListTbl(P_CON_COL_ZAIKOJIME_FLG_NO,xIdx)) = 2 Then
            xDenpyoNaiyo = P_CON_LABEL_ZAIKOKANRI
			xDisabled="disabled"
			xChkDisabled = "ChkDisabled"
        ElseIf CLng(apListTbl(P_CON_COL_KAIKAKEJIME_FLG,xIdx)) = 1 Then
            xDenpyoNaiyo = P_CON_LABEL_KAIKAKEJIME
			xDisabled="disabled"
			xChkDisabled = "ChkDisabled"
        ElseIf CLng(apListTbl(P_CON_COL_DENPYO_SEIGYO_KBN,xIdx)) <> 0 Then
            xDenpyoNaiyo = P_CON_LABEL_DENPYO_SEIGYO
			xDisabled="disabled"
			xChkDisabled = "ChkDisabled"
        End If

        'チェックON/OFF判断(検品ﾌﾗｸﾞが1ならチェックON)
		If CLng(apListTbl(P_CON_COL_KENPIN_FLG,xIdx)) = 1 Then
			xChecked="checked"
			xCheckCnt = xCheckCnt + 1
		Else
			xChecked = ""
		End If

		'返品ﾁｪｯｸ
		If apListTbl(P_CON_COL_DENPYO_KBN, xIdx) = "返品" Then
			xHenpin = "(返品)"
		Else
			xHenpin = ""
		End If

        '摘要の設定
        If CLng(apListTbl(P_CON_COL_TEKIYO, xIdx)) = 1 and CLng(xintTekiyoFlg) = 1 Then
            xstrTekiyo = "摘要有"
        Else
            xstrTekiyo = "&nbsp;"
        End If

        '発注差異の設定
        If CLng(apListTbl(P_CON_COL_HACCHUSAI_FLG, xIdx)) >= 1 Then
            xstrHacchuSai = "発注差異有"
        Else
            xstrHacchuSai = "&nbsp;"
        End If
    
        '<!--店舗名出力-->
        If CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd and _
           apstrWkComType <> CON_TENPO Then
        '前レコードと店舗CDが異なる And 本部ﾛｸﾞｵﾝ時、店舗名表示
            If xIdx <> 0 Then
                '先頭レコードではない場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblTenpo " width="100%">
                <tr><td>店舗名：<%=apListTbl(P_CON_COL_TENPO_NAME, xIdx)%></td></tr>
            </table>
        <%End If %>

        <!--部門名出力-->
        <%If (CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd or _
              CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> xBackBumonCd) and _
              (CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> "0") Then 
              '(前レコードと店舗CDが異なる Or 部門CDが異なる) And 部門が存在する時%>
            <%If xIdx <> 0 And _
                 Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = xBackTenpoCd Then
                '先頭レコードではなく、前レコード現レコードの店舗CDが同一の場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblBumon " width="100%">
                <tr><td>部門名：<%=apListTbl(P_CON_COL_BUMON_NAME, xIdx)%></td></tr>
            </table>
        <%End If %>

        <!--仕入先名出力-->
		<%If CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd or _
		     CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> xBackBumonCd or _
		     Cstr(apListTbl(P_CON_COL_SHIIRE_CD, xIdx)) <> xBackShiireCd Then
		'前レコードと店舗CDが異なる Or 部門CDが異なる Or 仕入先CDが異なる時%>
			<%If xIdx <> 0 And _
			     Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = xBackTenpoCd And _
			     Cstr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) = xBackBumonCd Then
                '先頭レコードではなく、前レコード現レコードの店舗CD・部門CDが同一の場合、テーブルを区切る%>
    			</table>
			<%End If%>
			<table align="center" class="tbl_radius tbl_shadow tbl_border tblShiire" width="100%">
            <tr class="trShiire">
                <td style="padding-left:10px;">仕入先名：<%=apListTbl(P_CON_COL_SHIIRE_NAME, xIdx)%></td>
            </tr>
		<%End If%>

            <tr class="<%=xBGColor %>">
                <td>
                    <table width="100%" class="tblDenpyo">
                    <tr height="20px">
                        <!--検品指定チェックボックス-->
                        <td width="35px">
						<span class="CheckBoxFramePhone <%=xChkDisabled%>">
                            <input type="checkbox" value="<%=apListTbl(P_CON_COL_DENPYO_NO, xIdx)%>" name="chkKenpin" id="idchkKenpin_<%=xIdx%>" <%=xChecked%> <%=xDisabled%>>
						</span>
                        </td>
                        <!--伝票番号-->
                        <td colspan="2">
                            <table width="100%">
                                <tr><td class="tdDenInfoHeader" align="left">伝票番号</td></tr>
                                <tr><td class="tdDenInfoField"  align="left"><%=apListTbl(P_CON_COL_DENPYO_NO, xIdx)%><%=xHenpin%></td></tr>
                            </table>
                        </td>
                        <!--発注差異/摘要-->
                        <td align="center" width="70px">
                        <%If xstrHacchuSai <> "&nbsp;" And xstrTekiyo <> "&nbsp;" Then%>
                            <%'発注差異・摘要ともに設定があれば改行して表示 %>
                            <font color="red" class="fontSmall"><%=xstrHacchuSai%><br><%=xstrTekiyo%></font>
                        <%Else%>
                            <font color="red" class="fontSmall"><%=xstrHacchuSai%><%=xstrTekiyo%></font>
                        <%End If%>
                        </td>
                        <td width="80px">
                            <input type="button" class="btnDenpyou" value="伝票表示" onclick="asjSubmit('<%=apListTbl(P_CON_COL_DENPYO_NO, xIdx)%>');" id="btnMDenpyo" name="btnMDenpyo">
                        </td>
                    </tr>
                    <tr height="20px">
                        <!--矢印ボタン-->
                        <td colspan="2" align="right">
                            <button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
                            <font id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼</font>
                            </button>
                        </td>
                        <!--発注日-->
                        <td width="60px">
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">発注日</td></tr>
                                <tr><td class="tdDenInfoField"  align="center"><%=cfSetSpace(Right(apListTbl(P_CON_COL_HACCHU_DATE, xIdx), 5))%></td></tr>
                            </table>
                        </td>
                        <!--仕入日-->
                        <td width="50px">
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">仕入日</td></tr>
                                <tr><td class="tdDenInfoField"  align="center"><%=cfSetSpace(Right(apListTbl(P_CON_COL_SHIIRE_DATE, xIdx), 5))%></td></tr>
                            </table>
                        </td>
                        <!--仕入金額-->
                        <td>
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">仕入金額</td></tr>
                                <tr><td class="tdDenInfoField"  align="right"><%=cfCommaEditing(apListTbl(P_CON_COL_HACCHU_KINGAKU, xIdx), 0)%></td></tr>
                            </table>
                        </td>
                    </tr>
                    <tr>
                        <td colspan="5">
                            <div id="divDenpyou_<%=xIdx%>" style="display:none;">
                            <table width="100%">
                            <tr>
                                <td><hr size="1"></td>
                            </tr>
                            <%If xDenpyoKbn <> "" Then %>
                                <tr>
                                    <td><%=xDenpyoKbn%></td>
                                </tr>
                            <%End If %>
                            <!--仕入先伝票番号-->
                            <tr>
                                <td>
                                    <table align="right" width="100%">
                                        <tr><td class="tdDenInfoHeader" align="left">仕入先伝票番号</td></tr>
                                        <tr><td class="tdDenInfoField"  align="left"><%=cfSetSpace(apListTbl(P_CON_COL_SHIIRE_DENPYO_NO, xIdx))%></td></tr>
                                    </table>
                                </td>
                            </tr>
                            <!--配送ﾊﾟﾀｰﾝ名-->
                            <tr>
                                <td>
                                    <table align="right" width="100%">
                                        <tr><td class="tdDenInfoHeader" align="left">配送ﾊﾟﾀｰﾝ名</td></tr>
                                        <tr><td class="tdDenInfoField"  align="left"><%=cfSetSpace(apListTbl(P_CON_COL_HAISOU_NAME, xIdx))%></td></tr>
                                    </table>
                                </td>
                            </tr>
                            <!--伝票起票-->
                            <tr>
                                <td>
                                    <table align="right" width="100%">
                                        <tr><td class="tdDenInfoHeader" align="left">伝票起票</td></tr>
                                        <tr><td class="tdDenInfoField"  align="left"><%=cfSetSpace(apListTbl(P_CON_COL_DENPYO_KIHYO, xIdx))%></td></tr>
                                    </table>
                                </td>
                            </tr>
                            <!--伝票内容-->
                            <tr>
                                <td>
                                    <table align="right" width="100%">
                                        <tr><td class="tdDenInfoHeader" align="left">伝票内容</td></tr>
                                        <tr><td class="tdDenInfoField"  align="left"><%=xDenpyoNaiyo%></td></tr>
                                    </table>
                                </td>
                            </tr>
                            <%If xintBikoFlg = 1 Then
                                '備考を表示する場合 %>
                                <tr>
                                    <td>
                                        <table align="right" width="100%">
                                            <tr><td class="tdDenInfoHeader" align="left">備考</td></tr>
                                            <tr><td class="tdDenInfoField"  align="left"><%=cfSetSpace(apListTbl(P_CON_COL_BIKO, xIdx))%></td></tr>
                                        </table>
                                    </td>
                                </tr>
					        <%End If%>
                            </table>
                            </div>
                        </td>
                    </tr>
                    
                    </table>
                </td>
            </tr>
	<%	xBackTenpoCd  = Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx))
		xBackBumonCd  = Cstr(apListTbl(P_CON_COL_BUMON_CD, xIdx))
		xBackShiireCd = Cstr(apListTbl(P_CON_COL_SHIIRE_CD, xIdx))
	Next
	%>
    </table>
	<input type="hidden" id="hidOpenedIndex"    value="" />     <!--開いている明細のIndex -->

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

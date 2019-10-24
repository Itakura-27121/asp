<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search_Tablet()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Tablet()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する(ﾀﾌﾞﾚｯﾄ用)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************

	'--------------------------------------------------
	' 明細一覧表示部
	'--------------------------------------------------
	Call asCreateHtml_Meisai_Search_Main_Tablet()


End Sub

Sub asCreateHtml_Meisai_Search_Main_Tablet()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Main_Tablet()
'*  機能概要    : 明細結果一覧表示部
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev.14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	Dim xIdx
	Dim xBGColor
	Dim xColSpan

    Dim xBackTenpoCd
    Dim xBackBumonCd
    Dim xBackShiireCd
    Dim xTableWidth
	
    Dim xstrBiko
    Dim xstrTekiyo
    Dim xstrHacchuSai

    Dim xDisabled
    Dim xChkDisabled
    Dim xCheckCnt
    Dim xChecked
    Dim xDenpyoNaiyo
    Dim xDenpyoKbn

    xTableWidth = "740px"

    xColSpan = 7
    If xintTekiyoFlg = 1 Then
        xColSpan = xColSpan + 1
    End If

%>
	<div id="idDisplayMeisai" class="denMeisaiBody" align="center">

    <table width="<%=xTableWidth%>" align="center" style="margin-top:10px;margin-bottom:10px;">
    <tr>
		<td width="*" align="left">
			<table align="center" width="100%">
			<tr>
			    <td align="left" width="100px">
			        <input type="button" value="全選択" style="width:100px; height:40px;" onclick="asChgAllChk(this);" / id="imgSelectAll" name="btnAllChk">
			    </td>
			    <td align="left">
			        <input type="button" value="全選択解除" style="width:120px; height:40px;padding:0px;" onclick="asChgAllChk(this);" / id="imgSelectAllCancel" name="btnAllCancel">
			    </td>
			</tr>
			</table>
		</td>
		<td width="300px" align="right">
			<table align="center" width="100%" class="tbl_radius tbl_shadow tbl_border" style="font-size:14pt;">
			<tr>
			    <td align="left"  class="cell_header" style="height:45px;width:120px;">伝票合計金額</td>
			    <td align="right" class="cell_field"  style="height:45px;width:*;"><%=FormatNumber(xlngSumKingaku, 0, -1 , 0, -1)%></td>
			</tr>
			</table>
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
    
        '<!--店舗名出力-->
        If CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd and apstrWkComType <> CON_TENPO Then
        '前レコードと店舗CDが異なる And 店舗ﾛｸﾞｵﾝ時以外の場合、店舗名表示
            If xIdx <> 0 Then
                '先頭レコードではない場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblTenpo " width="<%=xTableWidth%>">
                <tr><td>店舗名：<%=apListTbl(P_CON_COL_TENPO_NAME, xIdx)%></td></tr>
            </table>
        <%End If %>

        <!--部門名出力-->
        <%If (CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd or _
              CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> xBackBumonCd) and _
              (CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> "0") Then 
        '(前レコードと店舗CDが異なる Or 前レコードと部門CDが異なる) And 部門が存在する時%>
			<%If xIdx <> 0 And _
			     Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = xBackTenpoCd Then
                '先頭レコードではなく、前レコード現レコードの店舗CDが同一の場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblBumon " width="<%=xTableWidth%>">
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
			<table align="center" class="tbl_radius tbl_shadow tbl_border tblShiire" width="<%=xTableWidth%>">
            <tr class="trShiire">
                <td colspan="<%=xColSpan%>" style="padding-left:10px;">仕入先名：<%=apListTbl(P_CON_COL_SHIIRE_NAME, xIdx)%></td>
            </tr>
			<!--ﾍｯﾀﾞｰ部分-->
            <tr class="cell_header" style="color:white;" align="center">
				<td width="55px">検品<br>指定</td>
				<td width="55px">発注<br>差異</td>
                <%If xintTekiyoFlg = 1 Then %>
                    <td width="55px">摘要</td>
                <%End If %>
				<td width="*">伝票番号</td>
				<td width="85px">仕入金額</td>
				<td width="55px">区分</td>
				<td width="65px">仕入日</td>
				<td width="65px">発注日</td>
            </tr>
		<%End If%>

            <tr class="<%=xBGColor%>" style="height:40px;">
				<!--検品区分-->
                <td align="center">
					<span class="CheckBoxFrameTab <%=xChkDisabled%>">
						<input type="checkbox" value="<%=apListTbl(P_CON_COL_DENPYO_NO, xIdx)%>" name="chkKenpin" id="idchkKenpin_<%=xIdx%>" <%=xChecked%> <%=xDisabled%>>
					</span>
                </td>
                <!--発注差異-->
                <td align="center"><%=xstrHacchuSai%>
                </td>
			    <%If xintTekiyoFlg = 1 Then%>
                    <!--摘要-->
                    <td align="center"><%=xstrTekiyo%>
                    </td>
			    <%End If%>
                <!--伝票番号-->
                <td align="right">
					<table border="0" width="100%">
					<tr>
						<td align="left">
                            <button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
                            <font id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼</font>
                            </button>
						</td>
						<td align="right">
    					    <a href="#" onclick="asjSubmit('<%=apListTbl(P_CON_COL_DENPYO_NO, xIdx)%>');" style="padding:3px;" >
						    <%=apListTbl(P_CON_COL_DENPYO_NO, xIdx)%></a>
                        </td>
					</tr>
					<tr>
						<td colspan="2">
                            <div id="divDenpyou_<%=xIdx%>" style="display:none;">
                            <table width="100%">
                                <tr>
					                <td><hr size="1" /></td>
					            </tr>
					            <!--伝票内容-->
					            <%If xDenpyoKbn <> "" Then %>
					                <tr>
					                    <td><%=xDenpyoKbn%></td>
					                </tr>
					            <%End If %>
					            <!--仕入先伝票番号-->
					            <tr>
					                <td class="tdDenInfoHeader_Tablet" align="left">仕入先伝票番号</td>
					            </tr>
							    <tr>
								    <td class="tdDenInfoField" align="left"><%= cfSetSpace(apListTbl(P_CON_COL_SHIIRE_DENPYO_NO, xIdx))%></td>
							    </tr>
                                <%If xintBikoFlg = 1 Then %>
                                    <!-- 備考 -->
					                <tr>
					                    <td class="tdDenInfoHeader_Tablet" align="left">備考</td>
					                </tr>
							        <tr>
								        <td class="tdDenInfoField" align="left"><%= cfSetSpace(apListTbl(P_CON_COL_BIKO, xIdx))%></td>
							        </tr>
                                <%End If %>
					            <!--配送ﾊﾟﾀｰﾝ名-->
					            <tr>
					                <td class="tdDenInfoHeader_Tablet" align="left">配送ﾊﾟﾀｰﾝ名</td>
					            </tr>
							    <tr>
								    <td class="tdDenInfoField" align="left"><%= cfSetSpace(apListTbl(P_CON_COL_HAISOU_NAME, xIdx))%></td>
							    </tr>
					            <!--伝票起票-->
					            <tr>
					                <td class="tdDenInfoHeader_Tablet" align="left">伝票起票</td>
					            </tr>
							    <tr>
								    <td class="tdDenInfoField" align="left"><%= cfSetSpace(apListTbl(P_CON_COL_DENPYO_KIHYO, xIdx))%></td>
							    </tr>
					            <!--伝票内容-->
					            <tr>
					                <td class="tdDenInfoHeader_Tablet" align="left">伝票内容</td>
					            </tr>
							    <tr>
								    <td class="tdDenInfoField" align="left"><%= xDenpyoNaiyo%></td>
							    </tr>
                            </table>
                            </div>
					    </td>
					</tr>
					</table>
                </td>
                <!--仕入金額-->
                <td align="right"><%= cfCommaEditing(apListTbl(P_CON_COL_HACCHU_KINGAKU, xIdx), 0)%>
                </td>
				<!--区分-->
				<td align="center"><%=apListTbl(P_CON_COL_DENPYO_KBN, xIdx)%></td>
                <!--仕入日-->
                <td align="center"><%= Right(apListTbl(P_CON_COL_SHIIRE_DATE, xIdx), 5)%>
                </td>
                <!--発注日-->
                <td align="center"><%= Right(apListTbl(P_CON_COL_HACCHU_DATE, xIdx), 5)%>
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

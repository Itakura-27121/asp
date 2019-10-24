<%
Response.Charset = "Shift_JIS"

''<!-- meisai_ajax_serch_html.asp -->

Sub asCreateHtml_Meisai_Search_SmartPhone()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_Tablet()
'*  機能概要    : 検索結果一覧表示のHTMLを出力する(ｽﾏｰﾄﾌｫﾝ用)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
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
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.12.2  発注区分対象追加対応 by 藤本
'************************************************************************
	Dim xIdx
	Dim xBGColor

    Dim xBackKigyoCd
    Dim xBackTenpoCd
    Dim xBackBumonCd
	
    Dim xVisibleBtnCheckAll
    Dim xDisabled
    Dim xChkDisabled
    Dim xCheckCnt
    Dim xChecked
    Dim xDenpyoNaiyo
    Dim xDenpyoKbn
    Dim xMasterSaiText
    Dim xDenpyoKbnText
    Dim xChkboxVal
    Dim xBiko
    Dim xTekiyo
    Dim xEigyo_Picking(1, 1)
    Dim xIdx_EP

	'全選択・選択解除の表示可否
	xVisibleBtnCheckAll = "hidden"
	'買掛締制御ﾌﾗｸﾞ=0 and 伝票制御ﾌﾗｸﾞ=0 and ﾏｽﾀ単価差異=1 の伝票がある場合、ボタン表示
    For xIdx = 0 To UBound(apListTbl, 2)
	    If CInt(apListTbl(P_CON_COL_KAIKAKESHIME_FLG, xIdx)) = 0 and _
	       CInt(apListTbl(P_CON_COL_DENPYOSEIGYO_FLG, xIdx)) = 0 and _
	       CInt(apListTbl(P_CON_COL_MST_TANKA_SAI, xIdx)) = 1 Then
		    xVisibleBtnCheckAll = "visible"
            Exit For
	    End If
    Next

    'チェックボックス「全選択」「全選択解除」を制御
    Call csChkChgVal("frmMeisai.chkKenpin")
%>

	<div id="idDisplayMeisai" class="denMeisaiBody" align="center" style="margin-bottom:50px;">
    <form name="frmMeisai" onsubmit="return false;">

    <table align="center" width="100%" style="margin-top:10px;margin-bottom:10px;">
    <%If xVisibleBtnCheckAll = "visible" Then%>
    <tr>
		<td width="*" align="left">
            <table>
            <tr>
                <td align="left">
                    <input type="button" value="全選択" style="width:80px; height:30px;" onclick="csChkChgVal(true);" / id="imgSelectAll" name="btnAllChk">
                </td>
                <td align="left">
                    <input type="button" value="全選択解除" style="width:110px; height:30px;padding:0px;" onclick="csChkChgVal(false);" / id="imgSelectAllCancel" name="btnAllCancel">
                </td>
            </tr>
            </table>
		</td>
    </tr>
    <%End If%>
	<tr>
		<td align="center">
			<table>
			<tr>
			<td width="90px" align="right">
			    <input type="button" class="btnSubmit" value="ﾏｽﾀ単価反映" onclick="asExeShukka(this);" style="width:90px;padding:0 0 0 0;" id="imgMst_Tanka" name="imgMst_Tanka">
			</td>
			<td width="100px" align="right">
		        <input type="button" class="btnSubmit" value="売上伝票登録" onclick="asMoveShukkaKakutei(3);" style="width:100px;padding:0 0 0 0;" id="imgUriage_Ins" name="imgUriage_Ins">
			</td>
			<td width="100px" align="right">
		        <input type="button" class="btnSubmit" value="返品伝票登録" onclick="asMoveShukkaKakutei(4);" style="width:100px;padding:0 0 0 0;" id="imgHenpin_Ins" name="imgHenpin_Ins">
			</td>
			</tr>
			</table>
		</td>
	</tr>
    </table>
    <% 
	xBackKigyoCd = ""
	xBackTenpoCd  = ""
	xBackBumonCd  = ""
    
	For xIdx = 0 To ubound(apListTbl,2)
		'初期化
		xDisabled = ""
		xChecked  = ""
		xChkDisabled = ""
		xDenpyoNaiyo = "&nbsp;"
        xMasterSaiText = ""
        xDenpyoKbnText = ""
        
        'チェックON/OFF判断(ﾏｽﾀ単価反映ﾌﾗｸﾞが1ならチェックON)
		If CInt(apListTbl(P_CON_COL_MST_TANKAHANEI_FLG, xIdx)) = 1 Then
			xChecked="checked"
			xCheckCnt = xCheckCnt + 1
		Else
			xChecked = ""
		End If

		'新規伝票チェック
		If CStr(apListTbl(P_CON_COL_JISHA_DENPYO_NO, xIdx)) = P_CON_HENPIN_DISP Then
			'新規伝票
			xDenpyoKbn = "企業起票"
			xBGColor = "trHenpin"
		Else
			xDenpyoKbn = ""
			xBGColor = "cell_field"
		End If

        '伝票制御チェック(伝票制御区分ﾌﾗｸﾞが1なら非活性)
		If CInt(apListTbl(P_CON_COL_DENPYOSEIGYO_FLG, xIdx)) = 1 Then
		    xDisabled = "disabled"
		    xChkDisabled = "ChkDisabled"
	    	xDenpyoNaiyo = P_CON_LABEL_DENPYO_SEIGYO
		End If

		If CInt(apListTbl(P_CON_COL_KAIKAKESHIME_FLG, xIdx)) = 1 Then
    		'買掛締済み
		    xDisabled = "disabled"
		    xChkDisabled = "ChkDisabled"
			xDenpyoNaiyo = P_CON_LABEL_KAIKAKEJIME
		End If


		'出荷確定チェックボックスのValue値(企業CD:8桁+伝票番号:8桁)
		xChkboxVal = "'" & cfZeroFill(CLng(apListTbl(P_CON_COL_KIGYO_CD, xIdx)), 8) & cfZeroFill(CLng(apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)), 8) & "'"

		'*** マスタ単価差異 ***
		xMasterSaiText = "マスタとの単価差異有"
		If CInt(apListTbl(P_CON_COL_MST_TANKA_SAI, xIdx)) = 0 Then
    		'ﾏｽﾀ単価差異="無"
		    xDisabled = "disabled"
		    xChkDisabled = "ChkDisabled"
			xMasterSaiText = "&nbsp;"
		End If

		'摘要欄表示内容の設定
		If CInt(apListTbl(P_CON_COL_TEKIYO, xIdx)) = 1 Then
		    xTekiyo = "有"
		Else
		    xTekiyo = "&nbsp;"
        End If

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

		'*** 伝票区分 ***
	    '区分
	    Select Case CInt(apListTbl(P_CON_COL_DENPYO_KBN, xIdx))
	    Case 1
	        xDenpyoKbnText = "(返品)"
	    Case 3
	        xDenpyoKbnText = "(値引)"
	    Case Else
	        xDenpyoKbnText = "　"
	    End Select
		
        '<!--企業名出力-->
        If CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) <> xBackKigyoCd Then
        '前レコードと企業CDが異なる
            If xIdx <> 0 Then
                '先頭レコードではない場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblKigyo " width="100%" align="center">
                <tr><td>企業名：<%=apListTbl(P_CON_COL_KIGYO_NM, xIdx)%></td></tr>
            </table>
        <%End If %>

        <!--店舗名出力-->
        <%If CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) <> xBackKigyoCd or CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd Then
        '前レコードと企業CDが異なる Or 前レコードと店舗CDが異なる場合、店舗名表示
            If xIdx <> 0 Then
                '先頭レコードではない場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tblTenpo " width="100%" align="center">
                <tr><td>店舗名：<%=apListTbl(P_CON_COL_TENPO_NM, xIdx)%></td></tr>
            </table>
        <%End If %>

        <!--部門名出力-->
        <%If CStr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) <> xBackKigyoCd or _
              CStr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) <> xBackTenpoCd or _
              CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> xBackBumonCd Then
        '(前レコードと企業CDが異なる Or 前レコードと店舗CDが異なる Or 前レコードと部門CDが異なる時%>
			<%If xIdx <> 0 And _
			     Cstr(apListTbl(P_CON_COL_KIGYO_CD, xIdx)) = xBackKigyoCd and _
			     Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx)) = xBackTenpoCd Then
                '先頭レコードではなく、前レコード現レコードの企業CD・店舗CDが同一の場合、テーブルを区切る%>
                </table>
            <%End If %>
            <table class="tbl_radius tbl_shadow tbl_border tblBumon " width="100%" align="center">
                <%If CStr(apListTbl(P_CON_COL_BUMON_CD, xIdx)) <> "0" Then
    				'部門が存在する時%>
                    <tr class="trBumon"><td>部門名：<%=apListTbl(P_CON_COL_BUMON_NM, xIdx)%></td></tr>
                <%End If %>
        <%End If %>

            <tr class="<%=xBGColor %>">
                <td>
                    <table width="100%" class="tblDenpyo">
                    <tr height="20px">
                        <!--出荷確定チェックボックス-->
                        <td width="65px" align="center">
						<span class="CheckBoxFramePhone <%=xChkDisabled%>">
                            <input type="checkbox" value="<%=xChkboxVal%>" name="chkKenpin" id="idchkKenpin_<%=xIdx%>" <%=xChecked%> <%=xDisabled%>>
						</span>
                        </td>
                        <!--伝票番号-->
                        <td colspan="2">
                            <table width="100%">
                                <tr><td class="tdDenInfoHeader" align="left">伝票番号</td></tr>
                                <tr><td class="tdDenInfoField"  align="left"><%=apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%><%= xDenpyoKbnText %></td></tr>
                            </table>
                        </td>
						<!--ﾏｽﾀ単価差異-->
						<td align="center" width="60px">
							<font color="red" class="fontSmall"><%= xMasterSaiText %></font>
						</td>
                        <td width="80px">
                            <input type="button" class="btnDenpyou" value="伝票表示" onclick="asjSubmit('<%=apListTbl(P_CON_COL_KIGYO_DENPYO_NO, xIdx)%>', '<%=apListTbl(P_CON_COL_KIGYO_CD, xIdx)%>');" id="btnMDenpyo" name="btnMDenpyo">
                        </td>
                    </tr>
                    <tr height="20px">
                        <!--矢印ボタン-->
                        <td align="right">
                            <button class="disabledSwitchBtn" onclick="disabledSwitch('<%=xIdx%>');" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
                            <font id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼</font>
                            </button>
                        </td>
                        <!--発注区分対象-->
                        <td align="center">
                        <%If xintHacchuKbnFlg = 1 Then %>
                            <span>
			                <% If( CDbl(apListTbl(P_CON_COL_HACCHU_KBN_TAISHO, xIdx)) = 1 )Then %>
			                	<% = P_CON_TUIKAHACCHU_IMG %>
			                <% End If %>
                            </span>
                        <% End If %>
                        </td>
                        <!--納品日-->
                        <td width="50px">
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center"><%=xstrHidukeLbl %></td></tr>
                                <tr><td class="tdDenInfoField"  align="center"><%=Right(apListTbl(P_CON_COL_SHUKKA_DATE, xIdx), 5)%></td></tr>
                            </table>
                        </td>
                        <!--出荷金額-->
                        <td>
                            <table align="right" width="100%">
                                <tr><td class="tdDenInfoHeader" align="center">出荷金額</td></tr>
                                <tr><td class="tdDenInfoField"  align="right"><%=FormatNumber(apListTbl(P_CON_COL_SHUKKA_KINGAKU, xIdx), 0, -1, 0, -1)%></td></tr>
                            </table>
                        </td>
                    </tr>
					<!--隠れている部分↓↓↓-->
                    <tr>
                        <td colspan="5">
                            <div id="divDenpyou_<%=xIdx%>" style="display:none;">
                            <table width="100%">
                            <tr>
                                <td colspan="2"><hr size="1"/></td>
                            </tr>
                            <%If xDenpyoKbn <> "" Then %>
                                <tr>
                                    <td colspan="2"><%=xDenpyoKbn%></td>
                                </tr>
                            <%End If %>
		                    <%If xintTekiyoFlg = 1 Then%>
                                <!--摘要-->
                                <tr>
                                    <td colspan="2">
                                        <table align="right" width="100%">
                                            <tr><td class="tdDenInfoHeader" align="left">摘要</td></tr>
                                            <tr><td class="tdDenInfoField"  align="left"><%=xTekiyo%></td></tr>
                                        </table>
                                    </td>
                                </tr>
                            <%End If %>
                            <!--自社伝票番号-->
                            <tr>
                                <td colspan="2">
                                    <table align="right" width="100%">
                                        <tr><td class="tdDenInfoHeader" align="left">自社伝票番号</td></tr>
                                        <tr><td class="tdDenInfoField"  align="left"><%=cfSetSpace(apListTbl(P_CON_COL_JISHA_DENPYO_NO, xIdx))%></td></tr>
                                    </table>
                                </td>
                            </tr>
                            <!--営業所名・ﾋﾟｯｷﾝｸﾞ日(どちらも表示する場合のみ行を表示)-->
                            <%If xEigyoshoDispFlg = 1 or xintPickingbiFlg = 1  Then
                                For xIdx_EP = 0 To 1
                                    xEigyo_Picking(xIdx_EP, 0) = "&nbsp;"
                                    xEigyo_Picking(xIdx_EP, 1) = "&nbsp;"
                                Next
                                xIdx_EP = 0
                                If xEigyoshoDispFlg = 1 Then
                                    '営業所名を表示する場合
                                    xEigyo_Picking(xIdx_EP, 0) = "営業所名"
                                    xEigyo_Picking(xIdx_EP, 1) = cfSetSpace(apListTbl(P_CON_COL_EIGYOSHO_NM, xIdx))
                                    xIdx_EP = xIdx_EP + 1
                                End If
                                If xintPickingbiFlg = 1 Then
                                    'ﾋﾟｯｷﾝｸﾞ日を表示する場合
                                    xEigyo_Picking(xIdx_EP, 0) = "ﾋﾟｯｷﾝｸﾞ日"
                                    xEigyo_Picking(xIdx_EP, 1) = cfSetSpace(Right(apListTbl(P_CON_COL_PICKING_DATE, xIdx), 5))
                                End If
                             %>
                                <tr>
                                    <td style="width:70%;">
                                        <table align="right" width="100%">
                                            <tr><td class="tdDenInfoHeader" align="left"><%=xEigyo_Picking(0, 0) %></td></tr>
                                            <tr><td class="tdDenInfoField"  align="left"><%=xEigyo_Picking(0, 1) %></td></tr>
                                        </table>
                                    </td>
                                    <td style="width:30%;">
                                        <table align="right" width="100%">
                                            <tr><td class="tdDenInfoHeader" align="left"><%=xEigyo_Picking(1, 0) %></td></tr>
                                            <tr><td class="tdDenInfoField"  align="left"><%=xEigyo_Picking(1, 1) %></td></tr>
                                        </table>
                                    </td>
                                </tr>
                            <%End If %>
                            <!--配送ﾊﾟﾀｰﾝ名・伝票起票-->
                            <tr>
                                <td style="width:70%;">
                                    <table align="right" width="100%">
                                        <tr><td class="tdDenInfoHeader" align="left">配送ﾊﾟﾀｰﾝ名</td></tr>
                                        <tr><td class="tdDenInfoField"  align="left"><%=cfSetSpace(apListTbl(P_CON_COL_HAISO_PATTERN_NM, xIdx))%></td></tr>
                                    </table>
                                </td>
                                <td style="width:30%;">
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
                                            <tr><td class="tdDenInfoField"  align="left"><%=xBiko%></td></tr>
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
	<%	xBackKigyoCd = Cstr(apListTbl(P_CON_COL_KIGYO_CD, xIdx))
	    xBackTenpoCd = Cstr(apListTbl(P_CON_COL_TENPO_CD, xIdx))
		xBackBumonCd = Cstr(apListTbl(P_CON_COL_BUMON_CD, xIdx))
		
	Next
	%>
    </table>
	<input type="hidden" id="hidOpenedIndex"    value="" />     <!--開いている明細のIndex -->

    <table align="center" width="100%" style="margin-top:10px;margin-bottom:10px;">
	<tr>
		<td align="center">
			<table>
			<tr>
			<td width="90px" align="right">
			    <input type="button" class="btnSubmit" value="ﾏｽﾀ単価反映" onclick="asExeShukka(this);" style="width:90px;padding:0 0 0 0;" id="imgMst_Tanka" name="imgMst_Tanka">
			</td>
			<td width="100px" align="right">
		        <input type="button" class="btnSubmit" value="売上伝票登録" onclick="asMoveShukkaKakutei(3);" style="width:100px;padding:0 0 0 0;" id="imgUriage_Ins" name="imgUriage_Ins">
			</td>
			<td width="100px" align="right">
		        <input type="button" class="btnSubmit" value="返品伝票登録" onclick="asMoveShukkaKakutei(4);" style="width:100px;padding:0 0 0 0;" id="imgHenpin_Ins" name="imgHenpin_Ins">
			</td>
			</tr>
			</table>
		</td>
	</tr>
	
    <tr>
		<td align="center">
			<table width="100%">
			<tr>
				<td width="70px">
					<table align="center" width="100%" class="tbl_radius tbl_shadow tbl_border">
					<tr class="trHenpin"><td>&nbsp;</td></tr>
					</table>
				</td>
				<td>&nbsp;企業にて起票された伝票です</td>
			</tr>
	        <%If xintHacchuKbnFlg = 1 Then %>
			<tr>
				<td align="center" style="padding-top:4px">
					<% = P_CON_TUIKAHACCHU_IMG %>
				</td>
				<td style="padding-top:4px">&nbsp;通常締後の追加発注の伝票です</td>
			</tr>
			<% End If %>
			</table>
		</td>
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
		<input type="hidden" id="hidTekiyo"		        value="<%= xintTekiyo %>">          <!--摘要 -->
		<input type="hidden" id="hidBiko"		        value="<%= xintBiko %>">            <!--備考 -->
		<input type="hidden" id="hidHacchuKbn"	        value="<%= xintHacchuKbn %>">       <!--発注区分 -->
		<input type="hidden" id="hidTekiyoKbn"		    value="<%= xintTekiyoFlg %>">       <!--摘要非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidBikoKbn"		    value="<%= xintBikoFlg %>">         <!--備考非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidHacchuKbnFlg"	    value="<%= xintHacchuKbnFlg %>">    <!--発注区分非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidPickingbiKbn"		value="<%= xintPickingbiFlg %>">    <!--ﾋﾟｯｷﾝｸﾞ日非表示ﾌﾗｸﾞ -->
		<input type="hidden" id="hidTankaSai"		    value="<%= xintTankaSai %>">        <!--マスタ単価差異 -->
		<input type="hidden" id="hidTankaHaneiCnt"      value="<%= xTankaHaneiCnt %>">      <!--出荷確定対象件数 -->
		<input type="hidden" id="hidEigyoshoDispFlg"    value="<%= xEigyoshoDispFlg %>">    <!--営業所名非表示ﾌﾗｸﾞ -->
    	<input type="hidden" id="hidSysDate"            value="<%= apstrSysDate %>">

    </form>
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
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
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

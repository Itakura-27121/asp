<!-- update_ajax_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_DenpyoUpdate()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DenpyoUpdate()
'*  機能概要    : 伝票更新結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29 新規作成 by 森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
	Dim xIdx
	Dim xMaxPage
	
	Dim xMessage
	
	Select Case apintResultCode
	Case G_CON_RESULT_CODE_SUCCESSFUL
	    xMessage = MSG_INF003 & "<br>" & "伝票番号 : " & apstrDenpyoNumber
	Case P_CON_ERROR_CODE_UPDATEDATA_NONE
	    xMessage = "更新対象データがありませんでした。"
	Case Else
	    xMessage = MSG_ERR001
	End Select

%>
<%'更新処理結果を出力 
    Call asCreateHtml_ResultMessage(xMessage)
%>
<br />
<%
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '**更新完了時は受発注情報送信部を表示
        Call asCreateHtml_TransmitDiv()
        If apintHacchuSoushinMethod = P_CON_SOUSHIN_METHOD_KUBUN_CSVDL Then
%>
            <div id="divDownload"></div>
<%
        End If
    End If
%>
<%'送信部再表示用情報 %>
<form id="frmTransmitRedisp" name="frmTransmitRedisp">
<input type="hidden" id="hidDenpyoUpdateResult"	value="<%=apintResultCode %>" />
<input type="hidden" id="hidDenpyoRedispTransmitResult"	value="" />
<input type="hidden" id="strButtonId"	value="" />
<input type="hidden" id="strWorkCreateDate"	value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="strDefaultDenpyoNumber"	name="strDefaultDenpyoNumber"			value="<%=apstrDefaultDenpyoNumber %>">
<input type="hidden" id="dateDefaultNouhinbi"		name="dateDefaultNouhinbi"				value="<%=apdateDefaultNouhinbi %>">
<input type="hidden" id="lngShiiresakiHacchuKigyo"    value="<% = aplngKigyoCd %>" />
<input type="hidden" id="lngShiiresakiHacchuTenpo"    value="<% = apintTenpoCd %>" />
<input type="hidden" id="lngHacchuSakiShiiresaki"    value="<% = aplngShiiresakiCd %>" />
<input type="hidden" id="intEigyoshoCd" value="<% = apintEigyoshoCd %>" />
<input type="hidden" id="lngHacchuMotoShiiresaki" value="<% = aplngHacchumotoShiiresakiCd %>" />
<input type="hidden" id="intHacchuMotoEigyosho"   value="<% = apintHacchumotoEigyoshoCd %>" />
</form>


<form id="frmNewDenpyoCreate_ParamSubmit" name="frmNewDenpyoCreate_ParamSubmit">
	<input type="hidden"  name="hidShoriMode"               >
	<input type="hidden"  name="hidWkCreateDate_tnf070"         value = "<%=apstrWorkCreateDate%>">
	<input type="hidden"  name="hidHeaderJohoHojiSenniFlg"              value = "1">                                    <%'ヘッダ情報を保持し新規伝票を作成 %>
	<%'伝票ヘッダ情報 %>
	<input type="hidden"  name="strDefaultDenpyoNumber"         value = "<%=apstrDefaultDenpyoNumber%>">        <%'元伝票番号 %>
	<input type="hidden"  name="strHacchumotoDenpyoNumber"      value = "<%=apstrHacchumotoDenpyoNumber%>">     <%'発注元伝票番号 %>
	<input type="hidden"  name="dateHacchubi"                   value = "<%=apdateHacchubi%>">                  <%'発注日 %>
	<input type="hidden"  name="dateNouhinbi"                   value = "<%=apdateNouhinbi%>">                  <%'納品日 %>
	<input type="hidden"  name="lngKigyoCd"                     value = "<%=aplngKigyoCd%>">                    <%'企業CD %>
	<input type="hidden"  name="strKigyoName"                   value = "<%=apstrKigyoName%>">                  <%'企業名称 %>
	<input type="hidden"  name="intTenpoCd"                     value = "<%=apintTenpoCd%>">                    <%'店舗CD %>
	<input type="hidden"  name="strTenpoName"                   value = "<%=apstrTenpoName%>">                  <%'店舗名称 %>
	<input type="hidden"  name="lngShiiresakiCd"                value = "<%=aplngShiiresakiCd%>">               <%'発注先仕入先CD %>
	<input type="hidden"  name="strShiiresakiCd_Jisha"          value = "<%=apstrShiiresakiCd_Jisha%>">         <%'自社管理CD %>
	<input type="hidden"  name="strShiiresakiName"              value = "<%=apstrShiiresakiName%>">             <%'発注先仕入先名称 %>
	<input type="hidden"  name="intEigyoshoCd"                  value = "<%=apintEigyoshoCd%>">                 <%'発注先営業所CD %>
	<input type="hidden"  name="strEigyoshoName"                value = "<%=apstrEigyoshoName%>">               <%'発注先営業所名称 %>
	<input type="hidden"  name="lngHacchumotoShiiresakiCd"      value = "<%=aplngHacchumotoShiiresakiCd%>">     <%'中帳合仕入先CD %>
	<input type="hidden"  name="intHacchumotoEigyoshoCd"        value = "<%=apintHacchumotoEigyoshoCd%>">       <%'中帳合営業所CD %>
	<input type="hidden"  name="strHacchumotoShiiresakiName"    value = "<%=apstrHacchumotoShiiresakiName%>">   <%'中帳合名称 %>
	<input type="hidden"  name="strNouhinBikou"                 value = "<%=apstrNouhinBikou%>">                <%'納品備考 %>
	<input type="hidden"  name="strJuchuKakuteiBikou_1"         value = "<%=apstrJuchuKakuteiBikou_1%>">        <%'受注確定書備考1 %>
	<input type="hidden"  name="strJuchuKakuteiBikou_2"         value = "<%=apstrJuchuKakuteiBikou_2%>">        <%'受注確定書備考2 %>
	<input type="hidden"  name="strJuchuKakuteiBikou_3"         value = "<%=apstrJuchuKakuteiBikou_3%>">        <%'受注確定書備考3 %>
	<input type="hidden"  name="strHacchuBikou_1"               value = "<%=apstrHacchuBikou_1%>">              <%'発注書備考1 %>
	<input type="hidden"  name="strHacchuBikou_2"               value = "<%=apstrHacchuBikou_2%>">              <%'発注書備考2 %>
	<input type="hidden"  name="strHacchuBikou_3"               value = "<%=apstrHacchuBikou_3%>">              <%'発注書備考3 %>
	<input type="hidden"  name="intDenpyoNumberRequireFlg"      value = "<%=apintDenpyoNumberRequireFlg%>">     <%'発注元受信伝票番号必須フラグ %>
</form>

<%
End Sub

Sub asCreateHtml_TransmitDiv()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TransmitMeisai()
'*  機能概要    : 送信部分のHTMLを作成する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev14.5.29 新規作成 by 森川
'************************************************************************
    Dim xBtnPath            'ボタン画像パス
    Dim xBtnLbl             'ボタンラベル
    
    If apintHacchuSoushinMethod = P_CON_SOUSHIN_METHOD_KUBUN_CSVDL Then
        xBtnPath    = P_CON_IMG_BTN_SHOW_REDOWNLOAD
        xBtnLbl     ="再ダウンロード表示"
    Else
        xBtnPath    = P_CON_IMG_BTN_SHOW_RETRANSMIT
        xBtnLbl     ="再送信表示"
    End If
        

%>
<div id = "divTransmit" style="width:760px; margin-top:20px; margin-bottom:20px;">
    <table>
    <tr>
	    <td width="400px" class="cell_left">
			<img src="<% = P_CON_IMG_BTN_SHOW_RETRANSMIT %>" name="btnReTransmission" id="idReTransmit_JuchuKakutei"
			 alt="再送信表示" title="再送信表示" class="img_button nodisp"
			 onclick="asReDisplayUpdateResult(this.id);" />
		</td>
		<td width="400px" class="cell_left">
			<img src="<% = xBtnPath %>" name="btnReTransmission" id="idReTransmit_Hacchu"
			 alt="<%=xBtnLbl %>" title="<%=xBtnLbl %>" class="img_button nodisp"
			 onclick="asReDisplayUpdateResult(this.id);" />
		</td>
	</tr>
    <tr>
        <td style="height:120px; vertical-align:top;">
        <div id="divTransmit_JuchuKakutei">
        <%
            Call asCreateHtml_TransmitMeisai(P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI, _
                                             apstrJuchuKakuteiSoushinsakiLbl, _
                                             apintJuchuKakuteiSoushinMethod, _
                                             apstrJuchuKakutei_FAX, _
                                             apstrJuchuKakutei_MAIL, _
                                             apintJuchuKakuteiSoushinStatus, _
                                             apstrJuchuKakuteiSoushinName, _
                                             apstrDefaultDenpyoNumber, _
                                             apdateDefaultNouhinbi)
        %>
        <div>
        </td>
        <td style="height:120px; vertical-align:top;">
        <div id="divTransmit_Hacchu">
        <%
            Call asCreateHtml_TransmitMeisai(P_CON_SOUSHIN_INFO_KUBUN_HACCHU, _
                                             apstrHacchuSoushinsakiLbl, _
                                             apintHacchuSoushinMethod, _
                                             apstrHacchu_FAX, _
                                             apstrHacchu_MAIL, _
                                             apintHacchuSoushinStatus, _
                                             "Hacchusaki", _
                                             apstrDefaultDenpyoNumber, _
                                             apdateDefaultNouhinbi)
        %>
        </div>
        </td>
    </tr>
    </table>
    
</div>
<%
End Sub

Sub asCreateHtml_TransmitMeisai(ByVal vSoushinInfoKubun, ByVal vName, ByVal vSoushinMethod, ByVal vFax, ByVal vMail, ByVal vSoushinStatus, ByVal vSoushinsakiKubun, ByVal vDenpyoNo, ByVal vCreateNouhinbi)
'************************************************************************
'*  関数名      : Sub asCreateHtml_TransmitMeisai()
'*  機能概要    : 送信内容のHTMLを作成する
'*  引数        : ByVal vSoushinInfoKubun   : 送信内容区分   (IN)
'*              : ByVal vName               : 納品先/中帳合/発注先名   (IN)
'*              : ByVal vSoushinMethod      : FAX(=1)/MAIL(=2)/CSVDL(=9)(IN)
'*              : ByVal vFax                : Fax番号(IN)
'*              : ByVal vMail               : メールアドレス(IN)
'*              : ByVal vSoushinStatus      : 送信ステータス(IN)
'*              : ByVal vSoushinsakiKubun   : 送信先区分（納品先/中帳合/発注先）(IN)
'*              : ByVal vDenpyoNo           : 伝票番号(IN)
'*              : ByVal vCreateNouhinbi     : 伝票作成時納品日(IN)
'*  備考        : 
'*  更新履歴    : Rev14.5.29 新規作成 by 森川
'************************************************************************
    
    Dim xstrSoushinInfoLbl  '送信内容ラベル
    Dim xActiveFlg          '送信ボタン表示ﾌﾗｸﾞ
	Dim xStatusLbl          '送信ステータスラベル
	Dim xstrMethod          '送信方法区分(FAX/MAIL)
	Dim xContact            '送信先（FAX番号/MAILアドレス）           
	Dim xTempStatus         '送信ステータス
	Dim xBtnPath            'ボタン画像パス
	Dim xBtnType            'ボタン画像タイプ
	Dim xFunction           'ボタン押下時Javascript処理
	Dim xFontColor          '文字色指定クラス
	
    
    Select Case vSoushinInfoKubun
    Case P_CON_SOUSHIN_INFO_KUBUN_HACCHU
        xstrSoushinInfoLbl = "発注書"
    Case P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI
        xstrSoushinInfoLbl = "受注確定書"
    End Select
    
    Select Case cfTryCInt(vSoushinMethod,P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED)
	Case P_CON_SOUSHIN_METHOD_KUBUN_FAX
	    xstrMethod = "FAX"
	    xContact   = vFax
	Case P_CON_SOUSHIN_METHOD_KUBUN_MAIL
	    xstrMethod = "MAIL"
	    xContact   = vMail
	Case Else
	    xstrMethod = ""
	    xContact   = ""
	End Select
	
	xTempStatus = cfTryCInt(vSoushinStatus,P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT)
	xFontColor = ""
	
	'◆ステータスによって表示内容を制御
	Select Case xTempStatus
	Case P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	    '**送信不要**
	    xActiveFlg = False
	    xStatusLbl = "送信不要"
	Case P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
	    '**送信可**
	    xActiveFlg = True
		xBtnPath = P_CON_IMG_BTN_TRANSMIT_OFF
	    xBtnType = P_CON_BUTTON_TYPE_TRANSMIT_MEISAI
	    xStatusLbl = "送信"
	    xFunction  = "if(afConfirm_Transmit('" & vDenpyoNo & "', '" & vSoushinsakiKubun & "', '" & xstrMethod & "', '" & xContact & "')){"
	    xFunction  = xFunction & "asMeisaiTransmit('" & vSoushinsakiKubun & "', '" & vDenpyoNo & "', '" & vCreateNouhinbi & "', '" & P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI & "');}"

	Case P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT
	    '**手動送信**
	    xActiveFlg = True
	    xBtnPath = P_CON_IMG_BTN_DOWNLOAD_OFF
	    xBtnType = P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI
	    xStatusLbl = "ダウンロード"
	    xFunction  = "asExecute_DownLoad('" & vDenpyoNo & "','" & vCreateNouhinbi & "')"
	Case P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	    '**再送信**
	    xActiveFlg = True
	    If cfTryCInt(vSoushinMethod,P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED) = P_CON_SOUSHIN_METHOD_KUBUN_CSVDL Then
	        xBtnPath = P_CON_IMG_BTN_RE_DOWNLOAD_OFF
	        xBtnType = P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI
	        xStatusLbl = "再ダウンロード"
	        xFunction  = "asExecute_DownLoad('" & vDenpyoNo & "','" & vCreateNouhinbi & "')"
	    Else
	        xBtnPath = P_CON_IMG_BTN_RE_TRANSMIT_OFF
	        xBtnType = P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI
	        xStatusLbl = "再送信"
	        xFunction  = "if(afConfirm_Transmit('" & vDenpyoNo & "', '" & vSoushinsakiKubun & "', '" & xstrMethod & "', '" & xContact & "')){"
	        xFunction  = xFunction & "asMeisaiTransmit('" & vSoushinsakiKubun & "', '" & vDenpyoNo & "', '" & vCreateNouhinbi & "', '" & P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI & "');}"
	    End If
	Case P_CON_SOUSHIN_STATUS_DOWNLOAD_ERROR
	    '**ダウンロード失敗**
	    xActiveFlg = False
	    xStatusLbl = "エラーが発生したためダウンロードに失敗しました。"
	    xFontColor = "RedCharacter"
	Case P_CON_SOUSHIN_STATUS_DOWNLOAD_SUCCESS
	    '**ダウンロード成功**
	    xActiveFlg = False
	    xStatusLbl = "ダウンロードが完了しました。"
	Case P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR
	    '**送信失敗**
	    xActiveFlg = False
	    xStatusLbl = "エラーが発生したため送信に失敗しました。"
	    xFontColor = "RedCharacter"
	Case P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS
	    '**送信成功**
	    xActiveFlg = False
	    xStatusLbl = "送信が完了しました。"
	End Select

%>
    <table class="tbl_radius tbl_shadow tbl_border" width="400px;">
        <tr>
            <td class="cell_header cell_center" nowrap>
                <%=xstrSoushinInfoLbl %>送信
            </td>
        </tr>
        <tr>
            <td class="cell_field" style="height:60px;">
                <div style="padding-bottom:5px;">
		            <%=vName %>
	            </div>
	            <%If xActiveFlg Then %>
	            <div>
	                <table>
	                <tr>
	                    <td nowrap>
		                    <span class="left" style="padding-right:5px;">
		                        <img src="<% = xBtnPath %>" name="img_Transmit" id="id<%=cfIIf(xTempStatus = P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT, "Download","Transmit") %>_<%=vSoushinsakiKubun %>"
		                         class="img_button"
		                         onMouseOver="afOnMouseOverButtonImage('<%=xBtnType%>', '<%=vSoushinsakiKubun %>','9999')"
		                         onMouseOut="afOnMouseOutButtonImage('<%=xBtnType%>', '<%=vSoushinsakiKubun %>','9999')"
		                         alt="<%=xStatusLbl %>" title="<%=xStatusLbl %>"
		                         onclick="<%=xFunction %>" />
		                         <!--onclick="if(afConfirm_Transmit('<%=vDenpyoNo %>', '<%=vSoushinsakiKubun %>', '<%=xstrMethod %>', '<%'=vContact %>')){
		                                    asMeisaiTransmit('<%=vSoushinsakiKubun %>', '<%=vDenpyoNo %>', '<%=vCreateNouhinbi %>', '<%=P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI %>');}"
		                         alt="<%=xStatusLbl %>" title="<%=xStatusLbl %>" />-->
		                     </span>
		                     <span class="left forLinkText" style="padding-top:10px;" onclick="afShowTransmitLayer('<%=vSoushinsakiKubun %>', '<%=vSoushinMethod %>', '<%=vFax %>', '<%=vMail %>', '<%=vDenpyoNo %>', '<%=vCreateNouhinbi %>');">
		                        <%=xContact %>
		                    </span>
		                </td>
		            </tr>
		            </table>
		        </div>
		        <%Else %>
		        <div>
		            <table>
	                <tr>
	                    <td nowrap>
	                        <span class="left <%=xFontColor %>" style="font-weight:bold; padding-right:5px;">
	                            <%=xStatusLbl %>
	                        </span>
		                </td>
		            </tr>
		            </table>
	            </div>
	            <%End If %>
	            
            </td>
        </tr>
        </table>
<%
    If xTempStatus = P_CON_SOUSHIN_STATUS_CAN_TRANSMIT Then
%>
        <span class="right forLinkText" style="padding-top:10px;" id="idTransmitLbl_<%=vSoushinsakiKubun %>" onclick="asReDisplayUpdateResult(this.id);">
		    実際に送信を行わずに送信済みにする
		</span>
<%
    End If
End Sub
%>
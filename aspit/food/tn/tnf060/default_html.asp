<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand divCommandLock"
	Else
		'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ100%とする
		xDivHeaderWidth = "800px"
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
		xDivCommandClass = "divCommand"
	End If
%>
<!--[if lt IE 10]><html class="underIE9"><![endif]-->
<!--[if (gt IE 9)|!(IE)]><!--><html><!--<![endif]-->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TN_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tnf060/program.css?20140401a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div style="width:1114px">
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
			<!--#INCLUDE FILE="../tnf060/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tnf060/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>
</div>

<%
'デバッグモード向け共通処理呼出
Call csWriteHtmlDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>

<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain" style="width:1110px">
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 処理モードに応じて画面表示
		Select Case apintDefault_ShoriMode
			Case P_CON_SHORI_MODE_MEISAI
				Call asCreateHtml_Meisai()
			
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tnf060/error.asp"-->
		<%
	End If
	%>
</div>
<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />
<input type="hidden" id="hidScrollTop" value="0" />


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
</form>

<%'伝票入力機能遷移用フォーム %>
<form name="frmGotoTNF070" action="../../../food/tn/tnf070/default.asp" target="_self" method="post" onsubmit="return false">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidShoriMode"        value = "<%=P_CON_SHORI_MODE_KOUSHIN %>"/> <!--処理モード-->
    <input type="hidden" name="hidWkCreateDate"     value/> <!--作成日時-->
	<input type="hidden" name="hidDenpyoNo"         value/> <!--伝票番号-->
	<input type="hidden" name="hidCreateNouhinbi"   value/> <!--伝票作成時納品日-->
	<input type="hidden" name="hidDispCount"        value/> <!--表示件数-->
	<input type="hidden" name="hidCurrentPage"      value/> <!--現在ページ-->
	<input type="hidden" name="hidDispOrder"        value/> <!--表示順-->
</form>

<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtml()
%>

<%'Ajax処理待ちレイヤー%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>

<%
'--------------------------------------------------
' Javascript読み込み
'--------------------------------------------------
Call asCreateJavascriptHtml_Default
%>
</body>
</html>
<%
End Sub
%>




<%
Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Common_Message() 
'*  機能概要    : メッセージ表示用のHTMLを生成する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
<div id="idCommonMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%
End Sub

Sub asCreateHtml_ResultMessage(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessageHtml
'*  機能概要    : 結果メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
<div style="width:900px; margin-top:150px; margin-bottom:150px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

Sub asCreateHtml_ResultMessage_Layer(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessage_Layer
'*  機能概要    : 結果メッセージ表示HTMLを出力(レイヤ用に小さめ)
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>
<div style="width:600px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

'******
'*----- 明細表示用関数
'******
Sub asCreateHtml_MeisaiSearch(ByVal vintCallKubun, ByVal vintMeisaiType)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : ByVal vintCallKubun : 呼び出し元区分(IN) (0:Ajaxから 1:戻る処理から)
'*              : ByVal vintMeisaiType : 明細表示タイプ(1:検索実行押下時 2:受注確定書一括送信押下時)(IN)
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	
	'■変数宣言	
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xTempHedderCd       'ヘッダー項目CD
	Dim xTempRecordNumber   '行番号
	
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
	'ヘッダーCD・行番号の初期化
	xTempHedderCd = "0"
	xTempRecordNumber = 0
	
	If vintCallKubun = P_CON_CREATE_MEISAI_CALL_KUBUN_AJAX Then
        Response.Clear()
        Response.ContentType = "text/html"
        Response.Charset = "Shift_JIS"
    End If
%>
<div id="divPageButtons">
	<table>
	<tr>
	    <td width="100px" class="cell_center">
			<img src="<% = P_CON_IMG_BTN_SHOW_RETRANSMIT %>" name="btnReTransmission" id="btnReTransmission"
			 alt="再送信表示" title="再送信表示" class="img_button"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>		
		<td width="200px" class="cell_center">
		    <span class="forLinkText" onclick="afShowLayer('idTransmitStatus_DescriptionLayer');">
    			送信のステータスについて
		    </span>
		</td>		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;"
			 alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;"
			 alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>
		<td width="200px" class="cell_right" nowrap>
			<table>
	        	<tr>
	        		<td>
			            <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this.id);">
			            <% If aplngRecordCnt > 0 Then %>
			            <%	For xIdx = 1 To xMaxPage %>
				            <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			            <%	Next %>
			            <% Else %>
				            <option value="0" selected>0</option>
			            <% End If %>
			            </select>
			        </td>
			        <td>
			            /<% = xMaxPage %>ページ
			        </td>
			        <td width="60px" class="cell_left">
			            （<% = aplngDataCount %>件）
		            </td>
		        </tr>
		    </table>
		</td>
		
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;"
			 alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;"
			 alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_MeisaiSearch(this.id);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 30px">
			<table>
			<tr>
			    <td>
			        表示件数
			    </td>
			    <td>
			        <select id="intMeisaiDisplayCount" onchange="asReDisplay_MeisaiSearch(this.id);">
			        <% For xIdx = 0 To UBound(aparrMaxCount) %>
				        <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			        <% Next %>
			        </select>
			    </td>
			    <td>
			        件
			    </td>
			</tr>
			</table>
		</td>
		<td width="200px" class="cell_right" style="padding-right: 10px">
		    <table>
                <tr>
                    <td width="45px">
			            <table class="tbl_radius tbl_shadow tbl_border" width="100%"><tr><td class="cell_field cell_field_Unsent" style="height:20px" nowrap>&nbsp;</td></tr></table>
		            </td>
		            <td width="150px">
			            …最新伝票情報未送信
		            </td>
                </tr>
            </table>
		</td>
	</tr>
	</table>
</div>
<div id="divResult_MeisaiSearch">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	If vintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
	    '**検索ボタン押下時**
	    Call asCreateHtml_MeisaiSearch_TableHeader()
	    If aplngRecordCnt > 0 Then
		    For xIdx = 0 To aplngRecordCnt - 1
		        If xTempHedderCd <> CStr(aparrRecordTbl(P_CON_IDX_HEADER_CD, xIdx)) Then
		            '--ヘッダー行の出力
		            Select Case apintDisplayOrder
		            Case P_CON_DISPLAY_ORDER_HACCHUSAKI
		            %>
		                <tr>
		                    <td colspan="10" class="cell_header cell_header_yellow">発注先：<%=aparrRecordTbl(P_CON_IDX_HACCHUSAKI_NAME, xIdx) %></td>
		                </tr>
		            <%
		            Case P_CON_DISPLAY_ORDER_NOUHINSAKI
		            %>
		                <tr>
		                    <td colspan="10" class="cell_header cell_header_yellow">納品先：<%=aparrRecordTbl(P_CON_IDX_NOUHINSAKI_NAME, xIdx) %></td>
		                </tr>
		            <%
		            End Select
		            xTempHedderCd = CStr(aparrRecordTbl(P_CON_IDX_HEADER_CD, xIdx))
		        End If
		        '--明細行の出力
			    Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		    Next
	    End If
	Else
	   '**受注確定書一括送信ボタン押下時**
	   Call asCreateHtml_MeisaiJuchuAllTransmit_TableHeader()
	    If aplngRecordCnt > 0 Then
	        For xIdx = 0 To aplngRecordCnt - 1
	            '--明細行の出力
			    Call asCreateHtml_MeisaiJuchuAllTransmit_TableField(xIdx,xTempRecordNumber)
			    xTempRecordNumber = CLng(aparrRecordTbl(P_CON_JUCHUALL_IDX_RECORD_NUMBER, xIdx))
	        Next
	    End If
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="hidCurrentPage"		value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"			value="<% = xMaxPage %>" />
<input type="hidden" id="hidDispOrder"			value="<% = apintDisplayOrder %>" />
<input type="hidden" id="strSourceId" />
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 検索ボタン押下時の明細表示用
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
%>

<tr>
    <td style="border-top:hidden; border-left:hidden;" colspan="2"></td>
    <td class="cell_header_HacchumotoInfo cell_header cell_center" colspan="2">発注元</td>
    <td class="cell_header_HacchusakiInfo cell_header cell_center" >発注先</td>
    <td style="border-top:hidden; border-right:hidden;" colspan="5"></td>
</tr>
<tr>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap>伝票番号</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap>発注元伝票番号</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >納品先名<br/>受注確定書送信(前回送信日時)&nbsp;/&nbsp;送信先</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >中帳合名<br/>受注確定書送信(前回送信日時)&nbsp;/&nbsp;送信先</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >発注先名<br/>発注書送信(前回送信日時)&nbsp;/&nbsp;送信先</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >最終更新日時</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >発注日</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >納品日</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >区分</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >行数</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiJuchuAllTransmit_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiJuchuAllTransmit_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 受注確定書一括送信ボタン押下時の明細表示用
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
%>

<tr>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap>受注確定書送信先名<br/>送信&nbsp;/&nbsp;送信先</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >発注日</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >納品日</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap>発注元伝票番号</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap>伝票番号</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >発注先名</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >前回送信日時</td>
    <td class="cell_header_tnf060_Meisai cell_header cell_center" nowrap >最終更新日時</td>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	
%>
<tr>
    <%'伝票番号 %>
    <td class="cell_field_tnf060_Meisai cell_field cell_left" nowrap>
        <span class="forLinkText" onclick="asOnclickDenpyoNumber('<% = aparrRecordTbl(P_CON_IDX_DENPYO_NUMBER, vIdx) %>','<% = aparrRecordTbl(P_CON_IDX_DENPYO_CREATE_NOUHINBI, vIdx) %>');"><% = aparrRecordTbl(P_CON_IDX_DENPYO_NUMBER, vIdx) %></span>		
	</td>
	<%'発注元伝票番号 %>
	<td class="cell_field_tnf060_Meisai cell_field cell_left" nowrap>
	    <%=aparrRecordTbl(P_CON_IDX_RECEIVED_DENPYO_NUMBER, vIdx) %>
	</td>
	<%'納品先名/受注確定書送信 %>
	<%
	    Call asCreateHtml_Transmission(true, _
	                                   1, _
	                                   aparrRecordTbl(P_CON_IDX_NOUHINSAKI_NAME, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_NOUHINSAKI_SOUSHIN_METHOD, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_NOUHINSAKI_CONTACT, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_NOUHINSAKI_SOUSHIN_STATUS, vIdx), _
	                                   vIdx, _
	                                   "Nohinsaki", _
	                                   aparrRecordTbl(P_CON_IDX_DENPYO_NUMBER, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_DENPYO_CREATE_NOUHINBI, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_NOUHINSAKI_LAST_TRANSMIT_DATE, vIdx))
	%>
	<%'中帳合名/受注確定書送信 %>
	<%
	    Call asCreateHtml_Transmission((cfTryCInt(aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_EXIST_FLG, vIdx),0) = 1), _
	                                   1, _
	                                   aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_NAME, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_SOUSHIN_METHOD, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_CONTACT, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_SOUSHIN_STATUS, vIdx), _
	                                   vIdx, _
	                                   "Motoshiire", _
	                                   aparrRecordTbl(P_CON_IDX_DENPYO_NUMBER, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_DENPYO_CREATE_NOUHINBI, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_LAST_TRANSMIT_DATE, vIdx))
	%>
	<%'発注先名/発注書送信%>
	<%
	    Call asCreateHtml_Transmission(true, _
	                                   1, _
	                                   aparrRecordTbl(P_CON_IDX_HACCHUSAKI_NAME, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_HACCHUSAKI_SOUSHIN_METHOD, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_HACCHUSAKI_CONTACT, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_HACCHUSAKI_SOUSHIN_STATUS, vIdx), _
	                                   vIdx, _
	                                   "Hacchusaki", _
	                                   aparrRecordTbl(P_CON_IDX_DENPYO_NUMBER, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_DENPYO_CREATE_NOUHINBI, vIdx), _
	                                   aparrRecordTbl(P_CON_IDX_HACCHUSAKI_LAST_TRANSMIT_DATE, vIdx))
	%>
	<%'伝票前回更新日時 %>
	<td class="cell_field_tnf060_Meisai cell_field cell_center" nowrap>
	<%
	    Call asCreateHtml_LastTransmitDate(aparrRecordTbl(P_CON_IDX_DENPYO_LAST_UPDATE_DATE, vIdx), _
		                             P_CON_FORMATDATE_STATUS_DENPYO) 
	%>
	</td>
	<%'発注日 %>
	<td class="cell_field_tnf060_Meisai cell_field cell_center" nowrap>
		<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_IDX_HACCHU_DATE, vIdx)) %>
	</td>
	<%'納品日 %>
	<td class="cell_field_tnf060_Meisai cell_field cell_center" nowrap>
		<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_IDX_NOUHIN_DATE, vIdx)) %>
	</td>
	<%'区分 %>
	<td class="cell_field_tnf060_Meisai cell_field cell_center RedCharacter" nowrap>
		<%=afGetDenpyoKubun(aparrRecordTbl(P_CON_IDX_KUBUN, vIdx)) %>
	</td>
	<%'行数 %>
	<td class="cell_field_tnf060_Meisai cell_field cell_center" nowrap>
		<%=aparrRecordTbl(P_CON_IDX_GYOSU, vIdx) %>
	</td>
	
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiJuchuAllTransmit_TableField(ByVal vIdx, ByVal vRecordNumber)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiJuchuAllTransmit_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*              : ByVal vRecordNumber : 現在の行番号
'*  備考        : 
'*  更新履歴    : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	Dim xClass  '背景色指定クラス
	Dim xRowspan
	Dim xstrJuchuKakuteiSoushinName
	Dim xstrJuchuKakuteiSoushinsakiLbl
	Dim xintJuchuKakuteiSoushinMethod       '受注確定書送信方法区分
	Dim xstrJuchuKakuteiConstact            '受注確定書送信先
	Dim xintJuchuKakuteiSoushinStatus       '受注確定書送信ステータス
	Dim xstrJuchuKakuteiLastTransmitDate    '受注確定書最終送信日時
	
	xintJuchuKakuteiSoushinMethod = cfTryCInt(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_SOUSHIN_METHOD, vIdx),P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED)
	If xintJuchuKakuteiSoushinMethod <> P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED Then
	'--*納品先が"送信不要"でない場合
	    xstrJuchuKakuteiSoushinName         = "Nohinsaki"
	    xstrJuchuKakuteiSoushinsakiLbl      = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_NAME,vIdx))
	    xstrJuchuKakuteiConstact            = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_CONTACT,vIdx))
	    xintJuchuKakuteiSoushinStatus       = cfTryCInt(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_SOUSHIN_STATUS,vIdx),P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT)
	    xstrJuchuKakuteiLastTransmitDate    = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_LAST_TRANSMIT_DATE,vIdx)) 
	Else
	'--*納品先が"送信不要"の場合
	    If CInt(aparrRecordTbl(P_CON_JUCHUALL_IDX_MOTOSHIIRE_EXIST_FLG,vIdx)) = 0 Then
	    '---*中帳合がない場合
	        xstrJuchuKakuteiSoushinName         = "Nohinsaki"
	        xstrJuchuKakuteiSoushinsakiLbl      = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_NAME,vIdx))
	        xstrJuchuKakuteiConstact            = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_CONTACT,vIdx))
	        xintJuchuKakuteiSoushinStatus       = cfTryCInt(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_SOUSHIN_STATUS,vIdx),P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT)
	        xstrJuchuKakuteiLastTransmitDate    = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHINSAKI_LAST_TRANSMIT_DATE,vIdx))
	    Else
	        xintJuchuKakuteiSoushinMethod = cfTryCInt(aparrRecordTbl(P_CON_JUCHUALL_IDX_MOTOSHIIRE_SOUSHIN_METHOD, vIdx),P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED)
	        xstrJuchuKakuteiSoushinName         = "Motoshiire"
	        xstrJuchuKakuteiSoushinsakiLbl      = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_MOTOSHIIRE_NAME,vIdx))
	        xstrJuchuKakuteiConstact            = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_MOTOSHIIRE_CONTACT,vIdx))
	        xintJuchuKakuteiSoushinStatus       = cfTryCInt(aparrRecordTbl(P_CON_JUCHUALL_IDX_MOTOSHIIRE_SOUSHIN_STATUS,vIdx),P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT)
	        xstrJuchuKakuteiLastTransmitDate    = cfTryCstr(aparrRecordTbl(P_CON_JUCHUALL_IDX_MOTOSHIIRE_LAST_TRANSMIT_DATE,vIdx))
	    End If   
	End If
	
	xClass = ""
	If xintJuchuKakuteiSoushinStatus = P_CON_SOUSHIN_STATUS_CAN_TRANSMIT Then
	    xClass = "cell_field_Unsent"
	End If
	
	xRowspan = CInt(aparrRecordTbl(P_CON_JUCHUALL_IDX_GYOSU, vIdx))
%>
<tr>
<%If vRecordNumber <> CLng(aparrRecordTbl(P_CON_JUCHUALL_IDX_RECORD_NUMBER, vIdx)) Then%>
    <%'受注確定書送信情報%>
    <%
    Call asCreateHtml_Transmission(True, _
                                   xRowspan, _
	                               xstrJuchuKakuteiSoushinsakiLbl, _
	                               xintJuchuKakuteiSoushinMethod, _
	                               xstrJuchuKakuteiConstact, _
	                               aparrRecordTbl(P_CON_JUCHUALL_IDX_JUCHUKAKUTEI_SOUSHIN_STATUS, vIdx), _
	                               vIdx, _
	                               xstrJuchuKakuteiSoushinName, _
	                               aparrRecordTbl(P_CON_JUCHUALL_IDX_DENPYO_NUMBER, vIdx), _
	                               aparrRecordTbl(P_CON_JUCHUALL_IDX_DENPYO_DENPYO_CREATE_NOUHINBI, vIdx), _
	                               xstrJuchuKakuteiLastTransmitDate)
	%>
    <%'発注日 %>
	<td class=" cell_field cell_center <%=xClass %>" rowspan="<%=xRowspan %>" nowrap>
		<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_JUCHUALL_IDX_HACCHU_DATE, vIdx)) %>
	</td>
	<%'納品日 %>
	<td class=" cell_field cell_center <%=xClass %>" rowspan="<%=xRowspan %>" nowrap>
		<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHIN_DATE, vIdx)) %>
	</td>
	<%'発注元伝票番号 %>
	<td class=" cell_field cell_left <%=xClass %>" rowspan="<%=xRowspan %>" nowrap>
	    <%=aparrRecordTbl(P_CON_JUCHUALL_IDX_RECEIVED_DENPYO_NUMBER, vIdx) %>
	</td>
	
	<%'確認メッセージ・レイヤー表示用hidden項目 %>
	<input type="hidden" id="hidJuchuKakuteiAll_Soushinsaki_<%=vIdx %>" value="<%=xstrJuchuKakuteiSoushinsakiLbl %>" />
	<input type="hidden" id="hidJuchuKakuteiAll_Hacchubi_<%=vIdx %>" value="<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_JUCHUALL_IDX_HACCHU_DATE, vIdx)) %>" />
	<input type="hidden" id="hidJuchuKakuteiAll_Nouhinbi_<%=vIdx %>" value="<%=afFormatDate_MMDD(aparrRecordTbl(P_CON_JUCHUALL_IDX_NOUHIN_DATE, vIdx)) %>" />
	<input type="hidden" id="hidJuchuKakuteiAll_ReceivedDenpyoNumber_<%=vIdx %>" value="<%=aparrRecordTbl(P_CON_JUCHUALL_IDX_RECEIVED_DENPYO_NUMBER, vIdx) %>" />
<%End If %>
	<%'伝票番号 %>
    <td class=" cell_field cell_left <%=xClass %>" nowrap>
        <% = aparrRecordTbl(P_CON_JUCHUALL_IDX_DENPYO_NUMBER, vIdx) %>
	</td>
	<%'発注先名 %>
	<td class=" cell_field cell_left <%=xClass %>" nowrap>
		<%=aparrRecordTbl(P_CON_JUCHUALL_IDX_HACCHUSAKI_NAME, vIdx) %>
	</td>
	<%'前回送信日時 %>
	<td class=" cell_field cell_center <%=xClass %>" nowrap>
	<%
	    Call asCreateHtml_LastTransmitDate(xstrJuchuKakuteiLastTransmitDate, _
		                             xintJuchuKakuteiSoushinStatus) 
	%>
	</td>
	<%'最終更新日時 %>
	<td class=" cell_field cell_center <%=xClass %>" nowrap>
	<%
	    Call asCreateHtml_LastTransmitDate(aparrRecordTbl(P_CON_JUCHUALL_IDX_DENPYO_LAST_UPDATE_DATE, vIdx), _
		                             P_CON_FORMATDATE_STATUS_DENPYO) 
	%>
	</td>

</tr>

<%
End Sub

Sub asCreateHtml_Transmission(ByVal vExistFlg, ByVal vRowspan, ByVal vName, ByVal vSoushinMethod, ByVal vContact, ByVal vSoushinStatus, ByVal vIdx, ByVal vSoushinsakiKubun, ByVal vDenpyoNo, ByVal vCreateNouhinbi, ByVal vTransmitDate)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Transmission()
'*  機能概要    : 送信部分のHTMLを作成する
'*  引数        : ByVal vExistFlg           : 存在フラグ   (IN)
'*              : ByVal vRowspan            : Rowspan (IN)
'*              : ByVal vName               : 納品先/中帳合/発注先名   (IN)
'*              : ByVal vSoushinMethod      : FAX(=1)/MAIL(=2)/CSVDL(=9)(IN)
'*              : ByVal vContact            : Fax番号/メールアドレス(IN)
'*              : ByVal vSoushinStatus      : 送信ステータス(IN)
'*              : ByVal vIdx                : インデックス(IN)
'*              : ByVal vSoushinsakiKubun   : 送信先区分（納品先/中帳合/発注先）(IN)
'*              : ByVal vDenpyoNo           : 伝票番号(IN)
'*              : ByVal vTransmitDate       : 最終送信日時(IN)
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
	
	Dim xActiveFlg          '送信ボタン表示ﾌﾗｸﾞ
	Dim xStatusLbl          '送信ステータスラベル
	Dim xTransmitDateLbl    '前回送信日時
	Dim xClass              '背景色指定クラス
	Dim xFontColor          '文字色指定クラス
	Dim xstrMethod          '送信方法区分(FAX/MAIL)             
	Dim xTempStatus         '送信ステータス
	Dim xBtnPass            'ボタン画像パス
	Dim xBtnType            'ボタン画像タイプ
	
	Select Case cfTryCInt(vSoushinMethod,P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED)
	Case P_CON_SOUSHIN_METHOD_KUBUN_FAX
	    xstrMethod = "FAX"
	Case P_CON_SOUSHIN_METHOD_KUBUN_MAIL
	    xstrMethod = "MAIL"
	Case Else
	    xstrMethod = ""
	End Select
	
	xTempStatus = cfTryCInt(vSoushinStatus,P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT)
	xFontColor = ""
	    
	Select Case xTempStatus
	Case P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
	    xActiveFlg = False
	    xClass = "cell_field"
	    xStatusLbl = ""
	    If vSoushinsakiKubun = "Nohinsaki" And cfTryCInt(aparrRecordTbl(P_CON_IDX_MOTOSHIIRE_EXIST_FLG, vIdx),0) = 0 Then
	        xStatusLbl = "送信不要"
	    End If
	Case P_CON_SOUSHIN_STATUS_CAN_TRANSMIT
	    xActiveFlg = True
	    xClass = "cell_field_Unsent"
	    xBtnPass = P_CON_IMG_BTN_TRANSMIT_OFF
	    xBtnType = P_CON_BUTTON_TYPE_TRANSMIT_MEISAI
	    xStatusLbl = "送信"
	Case P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT
	    xActiveFlg = False
	    xClass = "cell_field"
	    xStatusLbl = "手動送信"
	Case P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED
	    xActiveFlg = False
	    xClass = "cell_field"
	    xStatusLbl = "送信済み"
	Case P_CON_SOUSHIN_STATUS_RE_TRANSMIT
	    xActiveFlg = True
	    xClass = "cell_field"
	    xBtnPass = P_CON_IMG_BTN_RE_TRANSMIT_OFF
	    xBtnType = P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI
	    xStatusLbl = "再送信"
	Case P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR
	    xActiveFlg = False
	    xClass = "cell_field"
	    xFontColor = "RedCharacter"
	    xStatusLbl = "エラーが発生したため送信に失敗しました。"
	Case P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS
	    xActiveFlg = False
	    xClass = "cell_field"
	    xStatusLbl = "送信が完了しました。"
	End Select
	
    
    If Not vExistFlg Then
        xClass = "cell_field"
    End If
%>
	<td class="cell_field_tnf060_Meisai <%=xClass %> cell_left" rowspan = "<%=vRowspan %>" nowrap>
	<%'中帳合がない場合の中帳合欄は空白
	If vExistFlg Then
	%>
	    <div style="padding-bottom:5px;">
		    <%=vName %>
	    </div>
	    <%If xActiveFlg Then %>
	    <div>
	        <table>
	        <tr>
	            <td nowrap>
		            <span style="padding-right:5px;">
		                <img src="<% = xBtnPass %>" name="img_Transmit" id="idTransmit_<%=vSoushinsakiKubun %>_<%=vIdx %>"
		                 class="img_button"
		                 onMouseOver="afOnMouseOverButtonImage('<%=xBtnType%>', '<%=vSoushinsakiKubun %>', <%=vIdx %>)"
		                 onMouseOut="afOnMouseOutButtonImage('<%=xBtnType%>', '<%=vSoushinsakiKubun %>', <%=vIdx %>)"
		                 onclick="if(afConfirm_Transmit('<%=vDenpyoNo %>', '<%=vSoushinsakiKubun %>', '<%=xstrMethod %>', '<%=vContact %>', '<%=vIdx %>')){
		                            asMeisaiTransmit('<%=vSoushinsakiKubun %>', '<%=vDenpyoNo %>', '<%=vCreateNouhinbi %>', '<%=P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI %>');}"
		                 alt="<%=xStatusLbl %>" title="<%=xStatusLbl %>" />
		            </span>
		            <%'最終送信日時
		            If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
		                Call  asCreateHtml_LastTransmitDate(vTransmitDate, xTempStatus)
		            End If
		            %>
		            <span style=" padding-right:5px;">&nbsp;/&nbsp;</span>
		            <span class="forLinkText" onclick="afShowTransmitLayer('<%=vSoushinsakiKubun %>', '<%=vDenpyoNo %>', '<%=vCreateNouhinbi %>', '<%=vIdx %>');">
		               <%=vContact %>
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
	                <span class="<%=xFontColor %>" style="font-weight:bold; padding-right:5px;"><%=xStatusLbl %></span>
	                <%'最終送信日時
	                If apintMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then
		                Call  asCreateHtml_LastTransmitDate(vTransmitDate, xTempStatus)
		            End If
		            %>
		        </td>
		    </tr>
		    </table>
	    </div>
	    <%End If %>
	    
		<input type="hidden" id="hidTransmitStatus_<%=vSoushinsakiKubun %>_<%=vIdx %>" value="<%=xTempStatus %>" />
	<%End If %>
	</td>
<%	
End Sub


Sub asCreateHtml_LastTransmitDate(ByVal vstrDate, ByVal vintStatus)
'************************************************************************
'*  関数名      : Sub asCreateHtml_LastTransmitDate()
'*  機能概要    : 前回送信日時・伝票更新日時のフォーマットを行う
'*  引数        : ByVal vstrDate    : 更新対象日時(IN)
'*              : ByVal vintStatus  : 更新対象ステータス(IN)
'*  戻り値      : "M/D HH:mm" もしくは "未送信"
'*  備考        : ステータスが「送信不要」「手動送信」の場合は空文字を返却
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'************************************************************************
    Dim xTemp
    Dim xClass      'クラス
    
    xTemp = cfTryCStr(vstrDate)
    xClass = ""
    
    If xTemp = "" Then
        xTemp = "(未送信)"
        xClass = xClass & " RedCharacter"
    Else
        
        If cfTryCInt(vintStatus, P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT) = P_CON_FORMATDATE_STATUS_DENPYO _
         Or apintMeisaiType = P_CON_MEISAI_TYPE_ALLTRANSMIT Then
            xTemp = afFormatDate_MD_HHMM(xTemp)
        Else
            xTemp = "(" & afFormatDate_MD_HHMM(xTemp) & ")"
        End If
        
    End If
    
    '送信ステータスによる表示設定
    Select Case cfTryCInt(vintStatus, P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT)
    Case P_CON_SOUSHIN_STATUS_CAN_TRANSMIT, _
        P_CON_SOUSHIN_STATUS_RE_TRANSMIT
    Case P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT, _
        P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT
        xTemp = ""
    Case P_CON_FORMATDATE_STATUS_DENPYO
        xClass = "center"
    End Select
    
%>
    <span class="<%=xClass %>" style="padding-right:5px; ">
        <%=xTemp %>
    </span>
<%  
End Sub

'******
'*----- 名称変換の関数群
'******

Function afGetComTypeConstName()
'************************************************************************
'*  関数名      : Function afGetComTypeConstName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : 無し
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
	Select Case apstrComType
	Case CON_ASPIT
		afGetComTypeConstName = "CON_ASPIT"
	Case CON_SIIRE
		afGetComTypeConstName = "CON_SIIRE"
	Case CON_HONBU
		afGetComTypeConstName = "CON_HONBU"
	Case CON_TENPO
		afGetComTypeConstName = "CON_TENPO"
	Case CON_SV
		afGetComTypeConstName = "CON_SV"
	Case CON_MAKERKBN
		afGetComTypeConstName = "CON_MAKERKBN"
	End Select
End Function


Function afFormatDate_MMDD(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afFormatDate_MMDD()
'*  機能概要    : 日付のフォーマットを行う
'*  引数        : ByVal vstrDate : 対象日付(IN)
'*  戻り値      : "MM/DD"の形式での日付
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xTemp
    xTemp = cfNullToDefault(vstrDate,"9999/99/99")
    If xTemp = "9999/99/99" Then
        afFormatDate_MMDD = ""
    Else
        afFormatDate_MMDD = Right(xTemp,5)
    End If
End Function

Function afFormatDate_MD_HHMM(ByVal vstrDateTime)
'************************************************************************
'*  関数名      : Function afFormatDate_MD_HHMM()
'*  機能概要    : 日付のフォーマットを行う
'*  引数        : ByVal vstrDateTime : 対象日付(yyyy/MM/dd hh:mm:ss)(IN)
'*  戻り値      : "M/D hh:mm"の形式での日付
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xDateTime
    Dim xTemp
    xDateTime = cfTryCStr(vstrDateTime)
    If xDateTime = "" Then
        afFormatDate_MD_HHMM = ""
    Else
        xTemp = cfIIf(Left(cfMonth(xDateTime),1) = 0, Right(cfMonth(xDateTime),1), cfMonth(xDateTime))
        xTemp = xTemp & "/" & cfIIf(Left(cfDay(xDateTime),1) = 0, Right(cfDay(xDateTime),1), cfDay(xDateTime))
        xTemp = xTemp & " " & Mid(cfFormatDateTime(xDateTime), 12, 5)
        afFormatDate_MD_HHMM = xTemp
    End If
End Function


Function afGetDenpyoKubun(ByVal vintDenpyoKubun)
'************************************************************************
'*  関数名      : Function afGetDenpyoKubun()
'*  機能概要    : 伝票区分のラベルを返却する
'*  引数        : ByVal vintDenpyoKubun : 伝票区分(IN)
'*  戻り値      : "返品"
'*  備考        : 伝票区分が返品(=2)の時のみ表示
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'************************************************************************
    Dim xTemp
    
    xTemp = cfTryCInt(vintDenpyoKubun,1)
    If xTemp = 2 Then
        afGetDenpyoKubun = "返品"
    Else
        afGetDenpyoKubun = ""
    End If


End Function
%>

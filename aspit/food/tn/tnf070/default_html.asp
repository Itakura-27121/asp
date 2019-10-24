<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev14.7.22　発注伝票一覧の受注確定書一括送信機能追加対応 by 森川
'************************************************************************
Dim xDivHeaderWidth
Dim xDivCommandClass

Dim xstrPreURL      '『戻る』用

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand divCommandLock"
	Else
		'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ100%とする
		xDivHeaderWidth = "800px"
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
		xDivCommandClass = "divCommand"
	End If
	
	If apintBeofre_ShoriMode = P_CON_SHORI_MODE_ICHIRAN Then
	    xstrPreURL = "../../../food/tn/tnf060/default.asp"
	Else
	    xstrPreURL = "./default.asp"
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
<link rel="StyleSheet" type="text/css" href="../tnf070/program.css?20150508a">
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
			<!--#INCLUDE FILE="../tnf070/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tnf070/title.asp"-->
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
			Case P_CON_SHORI_MODE_SHINKI, _
			     P_CON_SHORI_MODE_HENPIN, _
			     P_CON_SHORI_MODE_TEISEI, _
			     P_CON_SHORI_MODE_KOUSHIN, _
			     P_CON_SHORI_MODE_ETSURAN
				
				Call asCreateHtml_Meisai()
			
			'※処理モードが増えた場合はCase句を増やしてください
			'※処理モードが減った場合はCase句を減らしてください
			'※処理モードが１つでも、Select判定は残してください
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tnf070/error.asp"-->
		<%
	End If
	%>
</div>
<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />


<%'画面リロード用フォーム%>
<%'『返品・訂正伝票登録』用フォーム %>
<form name="frmHenpinTeisei" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden"  name="hidShoriMode"               >
	<input type="hidden"  name="hidWkCreateDate_tnf070"         value = "<%=apstrWorkCreateDate%>">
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
	
	<%'伝票一覧へ戻る用情報 %>
	<input type="hidden"  name="hidBeforeShoriMode"         value = "<%=apintDefault_ShoriMode %>">
	<input type="hidden"  name="hidWkCreateDate"            value = "<%=apstrWorkCreateDate_PreURL %>">
	<input type="hidden"  name="hidDenpyoNo"                value = "<%=apstrDefaultDenpyoNumber %>">
	<input type="hidden"  name="hidCreateNouhinbi"          value = "<%=apdateDefaultNouhinbi %>">
	<input type="hidden"  name="hidDispCount"               value = "<%=apintDispCount_PreURL %>">
	<input type="hidden"  name="hidCurrentPage"             value = "<%=apintCurrentPage_PreURL %>">
	<input type="hidden"  name="hidDispOrder"               value = "<%=apintDispOrder_PreURL %>">
	
</form>
<%'『戻る』用フォーム %>
<form name="frmBack" action="<%=xstrPreURL %>" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden"  name="hidShoriMode"               value = "<%=cfIIF(apintBeofre_ShoriMode=P_CON_SHORI_MODE_ICHIRAN,"",apintBeofre_ShoriMode) %>">
	<input type="hidden"  name="hidWkCreateDate_tnf070"     value = "<%=apstrWorkCreateDate%>">
	<input type="hidden"  name="hidWkCreateDate"            value = "<%=apstrWorkCreateDate_PreURL %>">
	<input type="hidden"  name="hidDenpyoNo"                value = "<%=apstrDefaultDenpyoNumber %>">
	<input type="hidden"  name="hidCreateNouhinbi"          value = "<%=apdateDefaultNouhinbi %>">
	<input type="hidden"  name="hidDispCount"               value = "<%=apintDispCount_PreURL %>">
	<input type="hidden"  name="hidCurrentPage"             value = "<%=apintCurrentPage_PreURL %>">
	<input type="hidden"  name="hidDispOrder"               value = "<%=apintDispOrder_PreURL %>">
</form>


<%
'全機能共通HTML読み込み
' ⇒二番目のレイヤが不要な場合は「csCommonDivHtml」に変更してください
Call csCommonDivHtmlSecond()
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
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
<br>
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
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
%>
<div style="width:900px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
    <% If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then %>
	    <div style="text-align:center; margin-top:5px">
	    <img src="<% = G_CON_IMG_BTN_NEWDENPYO_HEADERINFO_USE %>" id="imgNewDenpyoCreate_ParamSubmit" class="img_button"
	        alt="ヘッダ情報を保持し新規伝票を作成"	title="ヘッダ情報を保持し新規伝票を作成" onclick="frmNewDenpyoCreate_ParamSubmit.submit();" />
	    </div>
	<% End If %>
</div>
<%
End Sub

Sub asCreateHtml_ResultMessage_Layer(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_ResultMessage_Layer
'*  機能概要    : 結果メッセージ表示HTMLを出力(レイヤ用に小さめ)
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
%>
<div style="width:760px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

'******
'*----- 明細表示用の関数群
'******

Sub asCreateHtml_MeisaiSearch(ByVal vstrNouhinsakiName, ByVal vstrHacchusakiName)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : ByVal vstrNouhinsakiName : 納品先表示名称（食材検索表示時に使用）(IN)
'*              : ByVal vstrHacchusakiName : 発注先表示名称（食材検索表示時に使用）(IN)
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	Dim xMaxPage			'総ページ数
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	Dim xNouhinbiTextId
	
%>

<br />
<div id="divResult_MeisaiSearch">
    <table>
	    <%
	    Call asCreateHtml_DenpyoMeisai_TableHeader()
	    %>
	    <%
	    If aplngRecordCnt > 0 Then
		    For xIdx = 0 To aplngRecordCnt - 1
			    Call asCreateHtml_MeisaiSearch_TableField(xIdx)
		    Next
	    End If
	    %>
    	
	    <%
	    If apstrSourceId = "imgAddMeisai_CodeExist" Then
	    '食材検索レイヤー呼び出し部
	        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_SHINKI, P_CON_SHORI_MODE_KOUSHIN
                xNouhinbiTextId = "hidTempNouhinbi"
            Case Else
                xNouhinbiTextId = "dateNouhinbi"
            End Select
	    %>
	    <input type="button" id ="ShokuzaiSearchAreaOpener_TN" value="検索" style="cursor: pointer;" class="ShiiresakiHacchuShokuzaiSearchAreaOpener_TN nodisp"/>
	    <input type="hidden" id ="ShokuzaiSearchAreaOpener_TN_NouhinsakiLbl" value="<%=vstrNouhinsakiName %>" />
	    <input type="hidden" id ="ShokuzaiSearchAreaOpener_TN_HacchusakiLbl" value="<%=vstrHacchusakiName %>" />
	    <input type="hidden" id ="ShokuzaiSearchAreaOpener_TN_Id_TextField" value="strInputShokuzaiCd" />
	    <input type="hidden" id ="ShokuzaiSearchAreaOpener_TN_Id_Nouhinbi" value="<%=xNouhinbiTextId %>" />
	    <%
	    End If
	    %>
	    <input type="hidden" id="strInputShokuzaiCd"/>
    </table>
</div>    

<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
<input type="hidden" id="intShoriMode" value="<%=apintDefault_ShoriMode %>"/>
<input type="hidden" id="strWorkCreateDate"	value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="lngRecordCnt"			value="<% = aplngRecordCnt %>" />
<input type="hidden" id="strSourceId" />
<input type="hidden" id="intTargetRecord" />
<input type="hidden" id="intMeisaiClearFlg" value="0"/>
<%
End Sub




Sub asCreateHtml_DenpyoMeisai_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_DenpyoMeisai_TableHeader()
'*  機能概要    : 伝票明細のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
    Dim xColSpan
    
    xColSpan = 8
    
    '返品伝票の場合は「元伝票数量」列が増える
    If( apintDenpyoKubun = P_CON_DENPYOU_KUBUN_HENPIN )Then
        xColSpan = xColSpan + 2
    End If
    
    '処理モードが新規・更新の場合は「操作」列が増える
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_SHINKI, P_CON_SHORI_MODE_KOUSHIN
		xColSpan = xColSpan + 1
	End Select
%>
<tr class="tr_DenpyoMeisai_Header">
    <td class="cell_header_title cell_center" nowrap colspan="<%=xColSpan %>">
        <table width="100%">
        <tr>
            <td  nowrap width="30%"></td>
            <td class="cell_center" style="color:White;" nowrap width="40%">
                伝票明細情報
            </td>
            <td  nowrap width="30%">
            <%
            Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_SHINKI, P_CON_SHORI_MODE_KOUSHIN
            %>
            
                <table>
	                <tr>
	                    <td>
			                <img src="<% = P_CON_IMG_BTN_INSERT_RECORD %>" id="imgAddMeisai_CodeExist" class="img_button"
			                 alt="行追加"	title="行追加" onclick="asEditDenpyoMeisai(this.id,9999);"  />
	                    </td>
	                    <td>
			                <img src="<% = P_CON_IMG_BTN_INSERT_RECORD_CD_NONE %>" id="imgAddMeisai_CodeNone" class="img_button"
			                 alt="食材コード無し行追加"	title="食材コード無し行追加" onclick="asEditDenpyoMeisai(this.id);" />
	                    </td>
	                </tr>
	            </table>
	        <%End Select %>
            </td>
        </tr>
        </table>
    </td>
    
</tr>
<tr class="tr_DenpyoMeisai_Header">
	<td class="cell_header cell_center" nowrap>No</td>
	<td class="cell_header cell_center" nowrap>食材コード</td>
	<td class="cell_header cell_center" nowrap>企業食材コード</td>
	<td class="cell_header cell_center" nowrap>食材名</td>
	<td class="cell_header cell_center" nowrap>規格</td>
	<td class="cell_header cell_center" nowrap>入数</td>
	<% Select Case apintDenpyoKubun
	   Case P_CON_DENPYOU_KUBUN_HENPIN %>
		<td class="cell_header cell_center" colspan="2" nowrap>元伝票数量</td>
	<% End Select %>
	<td class="cell_header cell_center" nowrap>数量</td>
	<td class="cell_header cell_center" nowrap>単位</td>
	<%Select Case apintDefault_ShoriMode
	  Case P_CON_SHORI_MODE_SHINKI, P_CON_SHORI_MODE_KOUSHIN%>
	    <td class="cell_header cell_center" nowrap>操作</td>
	<%End Select%>
</tr>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'************************************************************************
	Const IDX_INDEX			        = 0
	Const IDX_ROWNUMBER		        = 1
	Const IDX_SHIIRESAKI_SHOKUZAICD	= 2
	Const IDX_KIGYO_SHOKUZAICD		= 3
	Const IDX_SHOKUZAI_NAME	        = 4
	Const IDX_KIKAKU	            = 5
	Const IDX_IRISU			        = 6
	Const IDX_AMOUNT			    = 7
	Const IDX_TANNIKUBUN	        = 8
	Const IDX_CASE_TANNI	        = 9
	Const IDX_SEPARATE_TANNI	    = 10
	Const IDX_MEISAI_REGISTEREDFLG	= 11
	Const IDX_CODE_EXISTFLG	        = 12
	Const IDX_AMOUNT_MOTODENPYO     = 13
	Const IDX_TANNIKUBUN_MOTODENPYO = 14
	
	Dim xintEditableKubun       '編集可能区分
	Dim xVisibleBtnUp           '「上へ」ボタン表示スタイル
	Dim xVisibleBtnDown         '「下へ」ボタン表示スタイル
	
	'編集可能区分の設定
	Select Case apintDefault_ShoriMode
	Case P_CON_SHORI_MODE_ETSURAN
	    '--*閲覧モードの場合
	    xintEditableKubun = P_CON_EDITABLE_KUBUN_ETSURAN
	Case P_CON_SHORI_MODE_TEISEI
	    '--*訂正モードの場合
	    xintEditableKubun = P_CON_EDITABLE_KUBUN_TEISEI
	Case P_CON_SHORI_MODE_HENPIN
	    '--*返品モードの場合
	    xintEditableKubun = P_CON_EDITABLE_KUBUN_HENPIN
	Case Else
	    If cfTryCInt(aparrRecordTbl(IDX_MEISAI_REGISTEREDFLG, vIdx),0) = 1 Then
	        '--*更新行の場合
	        If cfTryCInt(aparrRecordTbl(IDX_CODE_EXISTFLG, vIdx),0) = 1 Then
	            xintEditableKubun = P_CON_EDITABLE_KUBUN_REGISTERED_CODE_EXIST
	        Else
	            xintEditableKubun = P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE
	        End If
	    Else
	        '--*新規行の場合
	        If cfTryCInt(aparrRecordTbl(IDX_CODE_EXISTFLG, vIdx),0) = 1 Then
	            xintEditableKubun = P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST
	        Else
	            xintEditableKubun = P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE
	        End If
	    End If
	End Select
	
	'上下ボタン表示設定
	xVisibleBtnUp = "hidden"
	xVisibleBtnDown= "hidden"
	If aplngRecordCnt > 0 Then
	    If  vIdx > 0 Then
	        If cfTryCInt(aparrRecordTbl(IDX_MEISAI_REGISTEREDFLG, vIdx-1),0) = 0 Then
	            xVisibleBtnUp = "visible"
	        End If
	    End If
	    If  vIdx < aplngRecordCnt - 1 Then
	        xVisibleBtnDown = "visible"
	    End If
	End If
	
%>
<tr class="tr_DenpyoMeisai_Meisai">
    <%'行番号 %>
	<td class="cell_field cell_right" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_ROWNUMBER, vIdx)) %>
		<input type="hidden" id="intIndex_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_INDEX, vIdx) %>" />
		<input type="hidden" id="intRowNumber_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_ROWNUMBER, vIdx) %>" />
	</td>
	<%'仕入先食材CD %>
	<td class="cell_field cell_left" nowrap>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_SHOKUZAICD, vIdx)) %>
	</td>
	<%'企業食材CD %>
	<td class="cell_field cell_left" nowrap>
		<%Select Case xintEditableKubun
		  Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE, P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE
		%>
		    <input type="text" id="strKigyoShokuzaiCd_<% = vIdx %>" class="txtNum13" maxlength="13"
		     value="<%=aparrRecordTbl(IDX_KIGYO_SHOKUZAICD, vIdx) %>"/>
		<%Case Else%>
		    <% = cfHtmlEncode(aparrRecordTbl(IDX_KIGYO_SHOKUZAICD, vIdx)) %>
		<%End Select%>
	</td>
	<%'食材名%>
	<td class="cell_field cell_left" nowrap>
	    <%Select Case xintEditableKubun
		  Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE, P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE
		%>
		    <input type="text" id="strShokuzaiName_<% = vIdx %>" class="txtCode" maxlength="50"
		     value="<%=aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>"/>
		<%Case Else%>
		    <% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %>
		<%End Select%>
	</td>
	<%'規格%>
	<td class="cell_field cell_left" nowrap>
	    <%Select Case xintEditableKubun
		  Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE, P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE
		%>
		    <input type="text" id="strKikaku_<% = vIdx %>" class="txtCode" maxlength="50"
		    value="<%=aparrRecordTbl(IDX_KIKAKU, vIdx) %>"/>
		<%Case Else%>
		    <% = cfHtmlEncode(aparrRecordTbl(IDX_KIKAKU, vIdx)) %>
		<%End Select%>
	</td>
	<%'入数%>
	<td class="cell_field cell_right" nowrap>
	    <%Select Case xintEditableKubun
		  Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE, P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE
		%>
		    <input type="text" id="curIrisu_<% = vIdx %>" class="txtNum4" maxlength="4" value="<%= aparrRecordTbl(IDX_IRISU, vIdx) %>"/>
		<%Case Else%>
		    <% = cfHtmlEncode(aparrRecordTbl(IDX_IRISU, vIdx)) %>
		<%End Select%>
	</td>
	<% Select Case apintDenpyoKubun
	   Case P_CON_DENPYOU_KUBUN_HENPIN %>
		<%'元伝票数量%>
		<td class="cell_field cell_right cell_noborder_right" nowrap>
			<% = cfHtmlEncode(aparrRecordTbl(IDX_AMOUNT_MOTODENPYO, vIdx)) %>&nbsp;
		</td>
		<td class="cell_field cell_left cell_noborder_left" nowrap>
			<% = cfIIf( IsNull(aparrRecordTbl(IDX_AMOUNT_MOTODENPYO, vIdx)) = False , afGetTanniName(aparrRecordTbl(IDX_TANNIKUBUN_MOTODENPYO, vIdx), aparrRecordTbl(IDX_CASE_TANNI, vIdx), aparrRecordTbl(IDX_SEPARATE_TANNI, vIdx)) , "") %>
		</td>
	<% End Select %>
	<%'数量%>
	<td class="cell_field cell_right" nowrap>
		<% Select Case xintEditableKubun
		   Case P_CON_EDITABLE_KUBUN_ETSURAN %>
		   <% = cfHtmlEncode(aparrRecordTbl(IDX_AMOUNT, vIdx)) %>
		<% Case Else %>
		    <input type="text" id="curAmount_<% = vIdx %>" class="txtNum5" maxlength="5" value="<% = aparrRecordTbl(IDX_AMOUNT, vIdx) %>" />
		<% End Select %>
	</td>
	<%'単位%>
	<td class="cell_field cell_center" nowrap>
	    <%
	    Select Case xintEditableKubun
	    Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE, P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST, P_CON_EDITABLE_KUBUN_TEISEI, P_CON_EDITABLE_KUBUN_HENPIN
	    %>
		    <select id="intTanniKubun_<% = vIdx %>" class="selNum4">
		        <option value="<% = P_CON_TANNI_KUBUN_CASE %>"
		         <% = cfCompareToSelected(P_CON_TANNI_KUBUN_CASE, cfTryCInt(aparrRecordTbl(IDX_TANNIKUBUN, vIdx),P_CON_TANNI_KUBUN_CASE)) %>>
		            <% = cfTryCStr(aparrRecordTbl(IDX_CASE_TANNI, vIdx)) %>
		         </option>
		         <option value="<% = P_CON_TANNI_KUBUN_SEPARATE %>"
		         <% = cfCompareToSelected(P_CON_TANNI_KUBUN_SEPARATE, cfTryCInt(aparrRecordTbl(IDX_TANNIKUBUN, vIdx),P_CON_TANNI_KUBUN_CASE)) %>>
		            <% = cfTryCStr(aparrRecordTbl(IDX_SEPARATE_TANNI, vIdx)) %>
		         </option>
		     </select>
		<%Case Else%>
		    <%=afGetTanniName(aparrRecordTbl(IDX_TANNIKUBUN, vIdx), aparrRecordTbl(IDX_CASE_TANNI, vIdx), aparrRecordTbl(IDX_SEPARATE_TANNI, vIdx)) %>
        <%End Select%>		
	</td>
	<%Select Case apintDefault_ShoriMode
	  Case P_CON_SHORI_MODE_SHINKI, P_CON_SHORI_MODE_KOUSHIN
	%>
	    <%'操作%>
	    <td class="cell_field cell_center">
	        <%
	        Select Case xintEditableKubun
	        Case P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE, P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST
	        %>
	            <table>
	            <tr>
	                <td>
	                    <img src="<% = P_CON_IMG_MEISAI_UP_OFF %>" name="img_MeisaiUp" id="idMeisaiUp_<%=vIdx %>"
		                         class="img_button" style="visibility:<%=xVisibleBtnUp%>"
		                         onMouseOver="afOnMouseOverButtonImage('<%=P_CON_BUTTON_TYPE_MEISAI_UP%>', '','<%=vIdx %>')"
		                         onMouseOut="afOnMouseOutButtonImage('<%=P_CON_BUTTON_TYPE_MEISAI_UP%>', '','<%=vIdx %>')"
		                         alt="上へ" title="上へ"
		                         onclick="asEditDenpyoMeisai('Record_Up','<%=vIdx %>');" />
	                </td>
	                <td>
	                    <img src="<% = P_CON_IMG_MEISAI_DOWN_OFF %>" name="img_MeisaiDown" id="idMeisaiDown_<%=vIdx %>"
		                         class="img_button" style="visibility:<%=xVisibleBtnDown%>"
		                         onMouseOver="afOnMouseOverButtonImage('<%=P_CON_BUTTON_TYPE_MEISAI_DOWN%>', '','<%=vIdx %>')"
		                         onMouseOut="afOnMouseOutButtonImage('<%=P_CON_BUTTON_TYPE_MEISAI_DOWN%>', '','<%=vIdx %>')"
		                         alt="下へ" title="下へ"
		                         onclick="asEditDenpyoMeisai('Record_Down','<%=vIdx %>');" />
	                </td>
	                <td>
	                    <input type="button" value="削除" onclick="asEditDenpyoMeisai('imgDeleteMeisai','<%=vIdx %>');" />
	                </td>
	            </tr>
	            </table>
	        <%End Select%>
	    </td>
	<%End Select %>
</tr>
    <input type="hidden" id="intEditableKubun_<%=vIdx %>" value = "<%=xintEditableKubun %>"/>
<%
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% = apintResultCode %>" />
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
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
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

Function afGetShoriModeConstName(ByVal vintShoriMode)
'************************************************************************
'*  関数名      : Function afGetShoriModeConstName()
'*  機能概要    : 処理モードの定数名を返却する
'*  引数        : ByVal vintShoriMode : 処理モード（IN）
'*  戻り値      : 利用者区分の定数名
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Select Case vintShoriMode
    Case P_CON_SHORI_MODE_SHINKI
        afGetShoriModeConstName = "新規伝票登録"
    Case P_CON_SHORI_MODE_HENPIN
        afGetShoriModeConstName = "返品伝票登録"
    Case P_CON_SHORI_MODE_TEISEI
        afGetShoriModeConstName = "訂正伝票登録"
    Case P_CON_SHORI_MODE_KOUSHIN
        afGetShoriModeConstName = "伝票更新"
    Case P_CON_SHORI_MODE_ETSURAN
        afGetShoriModeConstName = "伝票閲覧"
    Case P_CON_SHORI_MODE_ICHIRAN
        afGetShoriModeConstName = "発注伝票一覧"
    End Select

End Function

Function afGetDenpyoKubun(ByVal vintDenpyoKubun)
'************************************************************************
'*  関数名      : Function afGetDenpyoKubun()
'*  機能概要    : 伝票区分のラベルを返却する
'*  引数        : ByVal vintDenpyoKubun : 伝票区分(IN)
'*  戻り値      : "返品"
'*  備考        : 伝票区分が返品(=2)の時のみ表示
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xTemp
    
    xTemp = cfTryCInt(vintDenpyoKubun,1)
    If xTemp = 2 Then
        afGetDenpyoKubun = "返品"
    Else
        afGetDenpyoKubun = ""
    End If


End Function

Function afFormatDate_YYYYMDW(ByVal vstrDate)
'************************************************************************
'*  関数名      : Function afFormatDate_YYYYMDW()
'*  機能概要    : 日付のフォーマットを行う
'*  引数        : ByVal vstrDate : 対象日付(IN)
'*  戻り値      : "YYYY年M月D日(W)"の形式での日付
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    Dim xDate
    Dim xTemp
    xDate = cfNullToDefault(vstrDate,"9999/99/99")
    If xDate = "9999/99/99" Then
        afFormatDate_YYYYMDW = ""
    Else
        xTemp = left(xDate,4) & "年" & mid(xDate,6,2) & "月" & right(xDate,2) & "日("
        xTemp = xTemp & WeekDayName(Weekday(xDate), True) & ")"
        afFormatDate_YYYYMDW = xTemp
    End If
End Function

Function afGetTanniName(ByVal vintTannikubun, ByVal vstrCaseName, ByVal vstrSeparateName)
'************************************************************************
'*  関数名      : Function afGetShoriModeConstName()
'*  機能概要    : 単位名称を返却する
'*  引数        : ByVal vintTannikubun : 単位区分（IN）
'*              : ByVal vstrCaseName : ケース単位名（IN）
'*              : ByVal vstrSeparateName : バラ単位名（IN）
'*  戻り値      : 単位名
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'************************************************************************
    
    If cfTryCInt(vintTannikubun,P_CON_TANNI_KUBUN_CASE) = P_CON_TANNI_KUBUN_CASE Then
        afGetTanniName = cfTryCStr(vstrCaseName)
    Else
        afGetTanniName = cfTryCStr(vstrSeparateName)
    End If

End Function



%>

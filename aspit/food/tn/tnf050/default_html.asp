<!-- default_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Default()
'*  機能概要    : 表示画面の制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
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
<link rel="StyleSheet" type="text/css" href="../tnf050/program.css?20140401a">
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
			<!--#INCLUDE FILE="../tnf050/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tnf050/title.asp"-->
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
		<!--#INCLUDE FILE="../tnf050/error.asp"-->
		<%
	End If
	%>
</div>
<input type="hidden" id="strLogName" value="<%= apstrLogName %>" />


<%'画面リロード用フォーム%>
<form name="frmReload" action="./default.asp" method="POST" target="_self" onsubmit="return false">
	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value>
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
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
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
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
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
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>
<div style="width:760px; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" style="text-align:center;"><%= vMessage %></div>
</div>
<%
End Sub

'******
'*----- Ajaxから呼び出す関数
'******

Sub asCreateHtml_MeisaiPageDiv(ByVal vMeisaiType, ByRef rMaxPage)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiPageDiv()
'*  機能概要    : 検索結果HTML（検索条件部・ページボタン部）を出力する
'*  引数        : ByVal vMeisaiType : 明細タイプ(IN)【1:検索結果 2:確認結果】
'*              : ByRef rMaxPage    : 総ページ数(OUT)
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xVisibleBtnPrev		'前ページボタン表示スタイル
	Dim xVisibleBtnNext		'次ページボタン表示スタイル
	Dim xIdx
	
	' 総ページ数
	rMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < rMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
Response.Clear()
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<%If vMeisaiType = P_CON_MEISAI_TYPE_CHECK Then %>
    <%If apblnExplanationDispFlg Then %>
    <div class="forMessage">
        発注入力情報とマスタ情報で仕入先が異なる場合、食材マスタに登録されていない場合は更新できません。
    </div>
    <table>
        <tr>
            <td width="45px">
			    <table class="tbl_radius tbl_shadow tbl_border" width="100%"><tr><td class="cell_field cell_field_Disabled" style="height:20px" nowrap>&nbsp;</td></tr></table>
		    </td>
		    <td width="90px">
			    …登録不可
		    </td>
        </tr>
    </table>
    <%End If %>
<%End If %>
<div id="divPageButtons">
	<table>
	
	<tr>
		<%If vMeisaiType = P_CON_MEISAI_TYPE_CHECK Then %>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL %>" id="imgSelectAll_MeisaiKakunin" class="img_button" alt="全選択" title="全選択"
			 onclick="asClickAll_Select_Cancel(1);" />
		</td>
		<td width="90px">
			<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" id="imgSelectAllCancel_MeisaiKakunin" class="img_button" alt="全選択解除" title="全選択解除"
			 onclick="asClickAll_Select_Cancel(0)" />
		</td>
		<%End If %>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る"
			 title="先頭ページに戻る" onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る"
			 title="前ページに戻る" onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="200px" class="cell_right" nowrap>
		    <table>
		    <tr>
		        <td>
			        <select id="intCurrentPage" class="selNum4" onchange="asReDisplay_MeisaiSearch(this);">
			        <% If aplngRecordCnt > 0 Then %>
			        <%	For xIdx = 1 To rMaxPage %>
				        <option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			        <%	Next %>
			        <% Else %>
				        <option value="0" selected>0</option>
			        <% End If %>
			        </select>
			    </td>
			    <td>
			        /<% = rMaxPage %>ページ
			    </td>
			    <td width="60px" class="cell_left">
			        （<% = aplngDataCount %>件）
		        </td>
			</tr>
			</table>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む"
			 title="次ページに進む" onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2_MeisaiSearch" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む"
			 title="最終ページに進む" onclick="asReDisplay_MeisaiSearch(this);" />
		</td>
		<td width="140px" class="cell_right" style="padding-right: 10px">
		    <table>
		    <tr>
		        <td>
			        表示件数
			    </td>
			    <td>
			        <select id="intMeisaiDisplayCount" class="selNum3" onchange="asReDisplay_MeisaiSearch(this);">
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
	</tr>
	</table>
</div>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableHeader()
'*  機能概要    : 検索・更新処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 更新処理後は更新エラーデータがある場合のみ表示
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
%>

<tr>
    <td class="cell_header cell_center" nowrap>伝票番号</td>
    <td class="cell_header cell_center" nowrap>食材コード</td>
    <td class="cell_header cell_center" nowrap>食材名</td>
    <td class="cell_header cell_center" nowrap>規格</td>
    <td class="cell_header cell_center" nowrap>入数</td>
    <td class="cell_header cell_center" nowrap>発注数量</td>
    <td class="cell_header cell_center" nowrap>単位</td>
    <td class="cell_header cell_center" nowrap>納品先名</td>
    <td class="cell_header cell_center" nowrap>仕入先名</td>
    <td class="cell_header cell_center" nowrap>納品日</td>
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiSearch_TableField(ByVal vMeisaiType, ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_TableField()
'*  機能概要    : 検索・更新処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vMeisaiType : 明細タイプ(IN)【1:検索結果 3:更新結果】
'*              : ByVal vIdx : インデックス(IN)
'*  備考        : 更新処理後は更新エラーデータがある場合のみ表示
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Const IDX_RECORD_MEISAI			    = 0
	Const IDX_DENPYO_NUMBER			    = 1
	'Const IDX_RECEIVED_DENPYO_NUMBER	= 2         '*[発注元受信伝票番号]は非表示となったため使用しない
	'Const IDX_KIGYOSHOKUZAI_CD			= 3         '*[企業食材CD]は非表示となったため使用しない
	Const IDX_SHOKUZAI_CD			    = 4
	Const IDX_SHOKUZAI_NAME			    = 5
	Const IDX_KIKAKU			        = 6
	Const IDX_IRISU		                = 7
	Const IDX_HACCHU_AMOUNT				= 8
	Const IDX_HACCHU_TANNI				= 9
	Const IDX_NOUHINSAKI_NAME			= 10
	Const IDX_SHIIRESAKI_NAME			= 11
	Const IDX_NOUHIN_DATE   			= 12
	
%>
<tr>
    <%'伝票番号 %>
    <td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(IDX_DENPYO_NUMBER, vIdx) %>
	</td>
	<%'食材ｺｰﾄﾞ %>
	<td class="cell_field cell_left" nowrap>
	    <%If vMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then %>
		<input type="text" id="strInputShokuzaiCd_<%= vIdx %>" style="width:160px;" maxlength="20" class="txtAlphabet"
		 onchange = "asOnChange_MeisaiInput(<%=vIdx%>);" value="<%=aparrRecordTbl(IDX_SHOKUZAI_CD, vIdx) %>"/>
		<input type="button" id ="ShokuzaiSearchAreaOpener_TN_<%= vIdx %>" value="検索" style="cursor: pointer;" class="ShiiresakiHacchuShokuzaiSearchAreaOpener_TN"
		 onclick="asOnChange_MeisaiInput(<%=vIdx%>);"/>
		<input type="hidden" id ="ShokuzaiSearchAreaOpener_TN_<%= vIdx %>_Id_TextField" value="strInputShokuzaiCd_<%= vIdx %>" />
		<input type="hidden" id ="ShokuzaiSearchAreaOpener_TN_<%= vIdx %>_ExistLabel" value="0" />
		<%Else %>
		    <%=aparrRecordTbl(IDX_SHOKUZAI_CD, vIdx) %>
		<%End If %>
	</td>
	<%'食材名 %>
	<td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx) %>
	</td>
	<%'規格%>
	<td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(IDX_KIKAKU, vIdx) %>
	</td>
	<%'入数%>
	<td class="cell_field cell_right" nowrap>
		<%=aparrRecordTbl(IDX_IRISU, vIdx) %>
	</td>
	<%'発注数量 %>
	<td class="cell_field cell_right" nowrap>
		<%=aparrRecordTbl(IDX_HACCHU_AMOUNT, vIdx) %>
	</td>
	<%'単位 %>
	<td class="cell_field cell_center" nowrap>
		<%=aparrRecordTbl(IDX_HACCHU_TANNI, vIdx) %>
	</td>
	<%'納品先名 %>
	<td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(IDX_NOUHINSAKI_NAME, vIdx) %>
	</td>
	<%'仕入先名 %>
	<td class="cell_field cell_left" nowrap>
		<%=aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx) %>
	</td>
	<%'納品日 %>
	<td class="cell_field cell_center" nowrap>
		<%=afFormatDate(aparrRecordTbl(IDX_NOUHIN_DATE, vIdx)) %>
	</td>
	<%If vMeisaiType = P_CON_MEISAI_TYPE_SEARCH Then %>
	<%'明細_インデックス %>
	<input type="hidden" id="intRecordMeisai_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_RECORD_MEISAI, vIdx) %>" />
	<%'明細_変更ﾌﾗｸﾞ %>
	<input type="hidden" id="intChangeFlg_<% = vIdx %>" class="Meisai_ChangeFlg" value="0" />
	<%End If %>
	
</tr>
<%
End Sub

Sub asCreateHtml_MeisaiAjax_Error(ByVal vMeisaiType)
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiAjax_Error()
'*  機能概要    : Ajax処理エラー時のHTMLを出力する
'*  引数        : ByVal vMeisaiType : 明細タイプ(IN)【1:検索結果 2:確認結果 3:更新結果】
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
	Dim xMessage
	
	'エラーメッセージの取得
	Select Case apintDefault_ErrCd
	Case P_CON_ERROR_CODE_TARGETDATA_NONE
	    Select Case vMeisaiType
	    Case P_CON_MEISAI_TYPE_SEARCH
	        xMessage = MSG_INF007
	    Case P_CON_MEISAI_TYPE_CHECK
	        xMessage = "確認対象のデータが存在しません。"
	    Case P_CON_MEISAI_TYPE_UPDATE
	        xMessage = "更新対象のデータが存在しません。"
	    End Select
	Case P_CON_ERROR_CODE_DATA_UPDATED
	    xMessage = MSG_ERR052
	Case Else
	    xMessage = MSG_ERR001
	End Select
	
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	'エラーメッセージ出力
	Call asCreateHtml_ResultMessage(xMessage)
%>
<input type="hidden" id="hidMeisaiAjaxResult" value="<% = apintDefault_ErrCd %>" />
<%'『戻る』用情報 %>
<input type="hidden" id="strWorkCreateDate"		value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="intMeisaiDisplayCount"	value="<% = apintDisplayCount %>" />
<input type="hidden" id="intCurrentPage"		value="1" />
<input type="hidden" id="hidCurrentPage"		value="1" />
<input type="hidden" id="strSourceId" />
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
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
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


Function afGetTanniKubunName(ByVal vintTanniKubun)
'************************************************************************
'*  関数名      : Function afGetTanniKubunName()
'*  機能概要    : 利用者区分の定数名を返却する
'*  引数        : ByVal vintTanniKubun : 単位区分(IN)
'*  戻り値      : 単位区分の名称
'*  備考        : [WTN_コード無し発注照会].[単位名称]があるため不使用
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Select Case cfTryCInt(vintTanniKubun,P_CON_TANNI_KUBUN_CASE)
    Case P_CON_TANNI_KUBUN_CASE
        afGetTanniKubunName = "ケース"
    Case P_CON_TANNI_KUBUN_SEPARATE
        afGetTanniKubunName = "バラ"
    End Select
End Function

Function afFormatDate(ByVal vstrNouhindate)
'************************************************************************
'*  関数名      : Function afFormatDate()
'*  機能概要    : 日付のフォーマットを行う
'*  引数        : ByVal vstrNouhindate : 納品日(IN)
'*  戻り値      : "MM/DD"の形式での日付
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'************************************************************************
    Dim xTemp
    xTemp = cfNullToDefault(vstrNouhindate,"9999/99/99")
    If xTemp = "9999/99/99" Then
        afFormatDate = ""
    Else
        afFormatDate = Right(xTemp,5)
    End If
End Function
%>

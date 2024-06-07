<!-- pattern_View5.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_View5.asp
'*  機能概要    : 会計連携ダウンロード：会計連携パターン設定HTML(抽出条件設定画面)
'*  備考        : 
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No26 by 吉村
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************

Sub asCreatePatternHtml_5()
'************************************************************************
'*  関数名      : Sub asCreatePatternHtml_5
'*  機能概要    : 会計連携パターン設定(抽出条件設定画面)の処理画面作成
'*  引数        : なし
'*  備考        :
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No26 by 吉村
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
Dim xType				'[M_会計連携DLﾊﾟﾀｰﾝ].[区分]
Dim xDLPatternName		'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝ名称]
Dim xOutputType			'[M_会計連携DLﾊﾟﾀｰﾝ].[出力形式]
Dim xOutputHeader		'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞ出力有無]
Dim xKaikeiCd			'[M_会計連携DLﾊﾟﾀｰﾝ].[会計ｿﾌﾄCD]
Dim xDLFileName			'[M_会計連携DLﾊﾟﾀｰﾝ].[DLﾌｧｲﾙ名]
Dim xViewName			'[M_会計連携DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]
Dim xIsSummary			'[M_会計連携DLﾊﾟﾀｰﾝ].[伝票集計]
Dim xOutputTani			'[M_会計連携DLﾊﾟﾀｰﾝ].[計上日集計]
Dim xBeforeDLStored		'[M_会計連携DLﾊﾟﾀｰﾝ].[DL前実行ｽﾄｱﾄﾞ名]
Dim xExistHeaderData	'[M_会計連携DLﾊﾟﾀｰﾝ].[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]
Dim xArchiveType		'[M_会計連携DLﾊﾟﾀｰﾝ].[圧縮形式]
Dim xTargetUser			'[M_会計連携DLﾊﾟﾀｰﾝ].[対象ユーザ]
Dim xManual				'[M_会計連携DLﾊﾟﾀｰﾝ].[説明]
Dim xKeihiKbnDispFlg	'[M_会計連携DLﾊﾟﾀｰﾝ].[経費区分表示ﾌﾗｸﾞ]
Dim xShiiresakiDispFlg	'[M_会計連携DLﾊﾟﾀｰﾝ].[仕入先表示ﾌﾗｸﾞ]
Dim xFcOwnerDispFlg		'[M_会計連携DLﾊﾟﾀｰﾝ].[FC企業表示ﾌﾗｸﾞ]
Dim xTenpoDispFlg		'[M_会計連携DLﾊﾟﾀｰﾝ].[店舗表示ﾌﾗｸﾞ]
Dim xOutSummaryType
Dim xDetailColCd		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[項目CD]
Dim xDetailWkOrder		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[wk項目順]
Dim xDetailHeadColName	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞ項目名]
Dim xDetailViewColName	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[対象View項目名]
Dim xDetailColType		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[項目型]
Dim xDetailColFixValue	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[固定出力内容]
Dim xDetailColLength	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[出力桁数]
Dim xDetailColScale		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[出力小数点桁数]
Dim xDetailFormat		'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[出力ﾌｫｰﾏｯﾄ]
Dim xDetailConvertKbn	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[変換区分]
Dim xDetailIsSummary	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[集計対象]
Dim xDetailIsHeaderData	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分]
Dim xDetailColFixType	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[固定出力区分]
Dim xDetailFormatTarget	'[WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾌｫｰﾏｯﾄ対象]
Dim xKeihiKbn
Dim xShireList
Dim xFcList
Dim xTenpoList
Dim xShireReverseFlg
Dim xFcReverseFlg
Dim xTenpoReverseFlg

Dim xZigyosyaKbnMisettei
Dim xZigyosyaKbnKazei
Dim xZigyosyaKbnMenzei
Dim xZigyosyaTorokuNbAri
Dim xZigyosyaTorokuNbNashi
Dim xSeikyusyoTyusyutsu

Dim xIdx
Dim xIdx2
Dim xZipFlg
Dim xTsvFlg
	xType				 = Request("hidType")
	xDLPatternName		 = Request("txtDLPatternName")
	xOutputType			 = Request("rdoOutputType")
	xOutputHeader		 = Request("chkOutputHeader")
	xKaikeiCd			 = Request("hidKaikeiCd")
	xDLFileName			 = Request("txtDLFileName")
	xViewName			 = Request("hidViewName")
	xIsSummary			 = Request("rdoIsSummary")
	xOutputTani			 = Request("rdoOutputTani")
	xOutSummaryType		 = Request("rdoOutSummaryType")
	xBeforeDLStored		 = Request("hidBeforeDLStored")
	xArchiveType		 = Request("rdoArchiveType")
	xTargetUser			 = Request("rdoTargetUser")
	xExistHeaderData	 = Request("hidExistHeaderData")
	xKeihiKbnDispFlg	 = Request("hidKeihiKbnDispFlg")
	xShiiresakiDispFlg	 = Request("hidShiiresakiDispFlg")
	xTenpoDispFlg		 = Request("hidTenpoDispFlg")
	xFcOwnerDispFlg		 = Request("hidFcOwnerDispFlg")
	xTenpoDispFlg		 = Request("hidTenpoDispFlg")
	xZipFlg				 = Request("hidZipFlg")
	xTsvFlg				 = Request("hidTsvFlg")
	If apSearchConfigListFlg = 0 Then
		xKeihiKbn			= 9
		xShireList			= "0"
		xFcList				= "0"
		xTenpoList			= "0"
		xShireReverseFlg	= "0"
		xFcReverseFlg		= "0"
		xTenpoReverseFlg	= "0"
		xZigyosyaKbnMisettei= "0"
		xZigyosyaKbnKazei	= "1"
		xZigyosyaKbnMenzei	= "2"
		xZigyosyaTorokuNbAri	= "1"
		xZigyosyaTorokuNbNashi	= "1"
		xSeikyusyoTyusyutsu	= "0"
	Else
		xKeihiKbn			= CInt(apSearchConfigListTbl(0,0))
		xShireList			= apSearchConfigListTbl(1,0)
		xFcList				= apSearchConfigListTbl(2,0)
		xTenpoList			= apSearchConfigListTbl(3,0)
		xShireReverseFlg	= apSearchConfigListTbl(4,0)
		xFcReverseFlg		= apSearchConfigListTbl(5,0)
		xTenpoReverseFlg	= apSearchConfigListTbl(6,0)
		xZigyosyaKbnMisettei	= cfIIf(Instr(apSearchConfigListTbl(7,0),P_CON_ZIGYOSYA_KBN_MISETTEI) > 0 ,P_CON_ZIGYOSYA_KBN_MISETTEI,"")
		xZigyosyaKbnKazei	= cfIIf(Instr(apSearchConfigListTbl(7,0),P_CON_ZIGYOSYA_KBN_KAZEI) > 0 ,P_CON_ZIGYOSYA_KBN_KAZEI,"")
		xZigyosyaKbnMenzei	= cfIIf(Instr(apSearchConfigListTbl(7,0),P_CON_ZIGYOSYA_KBN_MENZEI) > 0 ,P_CON_ZIGYOSYA_KBN_MENZEI,"")
		xZigyosyaTorokuNbAri	= apSearchConfigListTbl(8,0)
		xZigyosyaTorokuNbNashi	= apSearchConfigListTbl(9,0)
		xSeikyusyoTyusyutsu	= apSearchConfigListTbl(10,0)
	End If

	If apstrMessage <> "" Then
		Call asMake_MessageHtml(apstrMessage)
		Exit Sub
	End If
%>
<form action="default.asp" method="post" name="frmMain" onsubmit="return false">
	<div class="div_sub_title clearfix">
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP1_OFF %>" alt="ステップ１：パターン選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP2_OFF %>" alt="ステップ２：項目選択" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP3_OFF %>" alt="ステップ３：詳細設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP4_OFF %>" alt="ステップ４：定期出力設定" />
		</div>
		<div class="div_sub_title_item">
			<img src="<% = G_CON_IMG_ICON_STEP5_ON %>" alt="ステップ５：抽出条件設定" />
		</div>
	</div>
	<div class="clearfix" style="width: 600px; margin-bottom: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RETURN %>" alt="戻る" class="img_button left" style="margin:5px;" onclick="asjBackTStep4();" />
	</div>
    <div id="divDownloadOption" style="width:600px;">
	<table width="600px;" class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px;width:600px;">
		<colgroup>
			<col width="200px">
			<col width="450px">
		</colgroup>
		<tr>
			<td class="cell_header cell_center" colspan = "2">
				ダウンロードデータ抽出条件
			</td>
		</tr>
		<%If apintKeihiKbnFlg = "1" Then %>
		<tr id="idAreaKeihiKbn">
			<td class="cell_header">
				経費区分
			</td>
			<td class="cell_field">
				<label for="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_ALL) %>">
				<input type="radio" name="rdoKeihiKbn" id="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_ALL) %>" value="<% cwStr(P_CON_KBN_KEIHI_ALL) %>" <% =cfCompareToChecked(xKeihiKbn,P_CON_KBN_KEIHI_ALL)%>/>全て
				</label>
				<label for="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_KEIHIKAMOKU) %>">
				<input type="radio" name="rdoKeihiKbn" id="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_KEIHIKAMOKU) %>" value="<% cwStr(P_CON_KBN_KEIHI_KEIHIKAMOKU) %>" <% =cfCompareToChecked(xKeihiKbn,P_CON_KBN_KEIHI_KEIHIKAMOKU)%>/>経費科目のみ
				</label>
				<label for="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_SHIIREKAMOKU) %>">
				<input type="radio" name="rdoKeihiKbn" id="rdoKeihiKbn_<% cwStr(P_CON_KBN_KEIHI_SHIIREKAMOKU) %>" value="<% cwStr(P_CON_KBN_KEIHI_SHIIREKAMOKU) %>" <% =cfCompareToChecked(xKeihiKbn,P_CON_KBN_KEIHI_SHIIREKAMOKU)%>/>仕入科目のみ
				</label>
			</td>
		</tr>
		<% End If %>
		<%If apintShiiresakiFlg = "1" Then %>
		<tr id="idAreaShiiresakiSelect">
			<td class="cell_header_search ShiiresakiSearchAreaOpener">仕入先
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgShiireSakiSearch" class="img_button" style="vertical-align: middle;">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Shiiresaki_InitValue" name="Select_Shiiresaki_InitValue" value="<%= xShireList %>">
				<input type="hidden" id="idSelect_Shiiresaki_FlagNoSelect" name="Select_Shiiresaki_FlagNoSelect" value="1">
				<select id="idShiiresakiSelector" name="selShiireList" class="sel_100per"  multiple size="5"></select>
			    <input type="checkbox" id="chkSelectShiiresaki_Reverse" name="chkSelectShiiresaki_Reverse" value="1" <% = cfCompareToChecked(xShireReverseFlg, "1") %>>
			    <label for="chkSelectShiiresaki_Reverse" >選択仕入先以外を抽出</label>
			</td>
		</tr>
		<% End If %>
<%	'--- FC企業ﾃﾞｰﾀがある場合、ﾘｽﾄ表示
	If apintFcOwnerFlg = "1" Then 
		'--- ｼﾞｰﾛｸﾞｵﾝ時、FCｻﾞｰ企業ﾘｽﾄ
		If Right(Session("PROCID"), 1) = "1" Then
%>			
		<tr id="idAreaFCSelect">
			<td class="cell_header_search FCSorSecondSearchAreaOpener">FC企業名
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgTenpoSearch" class="img_button" style="vertical-align: middle;">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%= xFcList %>">
				<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="1">
				<select id="idKigyoSelector" name="selFCList" class="sel_100per" multiple size="5"></select>
				<input type="hidden" id="idSelect_Kigyo_NoSelectLabelType" name="Select_Kigyo_NoSelectLabelType" value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
			    <input type="checkbox" id="chkSelectFCOwner_Reverse" name="chkSelectFCOwner_Reverse" value="1" <% = cfCompareToChecked(xFcReverseFlg, "1") %>>
			    <label for="chkSelectFCOwner_Reverse" >選択FC企業以外を抽出</label>
			</td>
		</tr>
<%		'--- 通常本部ﾛｸﾞｵﾝ時、FCｼﾞｰ企業ﾘｽﾄ
		Else
%>
		<tr id="idAreaFCSelect">
			<td class="cell_header_search FCOwnerSecondSearchAreaOpener">FC企業名
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgTenpoSearch" class="img_button" style="vertical-align: middle;">
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_FCOwner_InitValue"	name="Select_FCOwner_InitValue"	   value="<%= xFcList %>">
				<input type="hidden" id="idSelect_FCOwner_FlagNoSelect" name="Select_FCOwner_FlagNoSelect" value="1">
				<select id="idFCOwnerSelector" name="selFCList" class="sel_100per" multiple size="5" ></select>
			    <input type="checkbox" id="chkSelectFCOwner_Reverse" name="chkSelectFCOwner_Reverse" value="1" <% = cfCompareToChecked(xFcReverseFlg, "1") %>>
			    <label for="chkSelectFCOwner_Reverse" >選択FC企業以外を抽出</label>
			</td>
		</tr>
<%		End If
	End If
	If apintTenpoFlg = "1" Then 
%>
		<tr id="idAreaTenpoSelect">
			<td class="cell_header_search TenpoSearchAreaOpener">店舗
				<img src="<%cwStr(G_CON_IMG_ICON_SEARCH_ICON_TS)%>" id="imgTenpoSearch" class="img_button" style="vertical-align: middle;"></td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= xTenpoList %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<select id="idTenpoSelector" name="selTenpoList" class="sel_100per"  multiple size="5"></select>
			    <input type="checkbox" id="chkSelectTenpo_Reverse" name="chkSelectTenpo_Reverse" value="1" <% = cfCompareToChecked(xTenpoReverseFlg, "1") %>>
			    <label for="chkSelectTenpo_Reverse" >選択店舗以外を抽出</label>
			</td>
		</tr>
<%	End If %>
    <%If apintShiiresakiFlg = "1" Then %>
		<tr id="idAreaZigyosyaKbn">
			<td class="cell_header" rowspan="1">
				事業者区分
			</td>
			<td class="cell_field">
                <input type="checkbox" name="chkZigyosyaKbn" id="chkZigyosyaKbnMisettei" value="<%= P_CON_ZIGYOSYA_KBN_MISETTEI %>"  <% = cfCompareToChecked(xZigyosyaKbnMisettei, "0") %>>
                <label for="chkZigyosyaKbnMisettei">未設定</label>
                <input type="checkbox" name="chkZigyosyaKbn" id="chkZigyosyaKbnKazei" value="<%= P_CON_ZIGYOSYA_KBN_KAZEI %>"  <% = cfCompareToChecked(xZigyosyaKbnKazei, "1") %>>
                <label for="chkZigyosyaKbnKazei">課税事業者</label>
                <input type="checkbox" name="chkZigyosyaKbn" id="chkZigyosyaKbnMenzei" value="<%= P_CON_ZIGYOSYA_KBN_MENZEI %>"  <% = cfCompareToChecked(xZigyosyaKbnMenzei, "2") %>>
                <label for="chkZigyosyaKbnMenzei">免税事業者</label>
            </td>
		</tr>
        <tr id="idAreaZigyosyaTorokuNb">
			<td class="cell_header" rowspan="1">
				事業者登録番号
			</td>
            <td class="cell_field">
                <input type="checkbox" name="chkZigyosyaTorokuNbAri" id="chkZigyosyaTorokuNbAri" value="<%= P_CON_ZIGYOSYA_NUMBER_ARI %>" <% = cfCompareToChecked(xZigyosyaTorokuNbAri, P_CON_ZIGYOSYA_NUMBER_ARI) %>>
                <label for="chkZigyosyaTorokuNbAri">登録有り</label>
                <input type="checkbox" name="chkZigyosyaTorokuNbNashi" id="chkZigyosyaTorokuNbNashi" value="<%= P_CON_ZIGYOSYA_NUMBER_NASHI %>" <% = cfCompareToChecked(xZigyosyaTorokuNbNashi, P_CON_ZIGYOSYA_NUMBER_NASHI) %>>
                <label for="chkZigyosyaTorokuNbNashi">登録無し</label>
            </td>
		</tr>
    <% End If %>
    <%If apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg = "1" AND apModuleUserKigyo_Setting >= 1 AND apSyoninRoute_Setting >= 1 Then %>
        <tr id="idAreaSeikyusyoTyusyutsu">
			<td class="cell_header" rowspan="1">
                <span class="spanDescriptionLink" onclick="cfShowDescription(this, 'TSF230_SeikyusyoSyoninzumi')">
				  請求書システム承認データ抽出
                </span>
			</td>
			<td class="cell_field">
                <input type="checkbox" name="chkSeikyusyoTyusyutsu" id="chkSeikyusyoTyusyutsu" value="<%= P_CON_SEIKYUSYO_TYUSYUTSU %>" <% = cfCompareToChecked(xSeikyusyoTyusyutsu, P_CON_SEIKYUSYO_TYUSYUTSU) %>>
				<label for="chkSeikyusyoTyusyutsu">請求書システム承認済データのみ抽出する</label>
			</td>
		</tr>
    <% End If %>

	</table>
	</div>
	<div class="clearfix" style="width: 600px; margin-top: 5px">
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" alt="リセット" class="img_button right" onclick="asResetStep5();"/>
	</div>

<%	'hidden項目
%>
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目 -->
	<input type="hidden" id="idSelect_Common_KitenDay"	   name="Select_Common_KitenDay"	 value="<%= apstrDefault_KitenDay%>">
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintDefault_FcMode%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= Session("wk_ComCd")%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= Session("LogonId")%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_FormId"	   name="Select_Common_FormId"		 value="frmMain">
		
	<input type="hidden" name="hidDispMode" value="1">
	<input type="hidden" name="hidStep">
	<input type="hidden" name="hidShoriMode" value="<% = Request("hidShoriMode") %>">
	<input type="hidden" name="hidSessionId" value="<% = apstrSessionId %>">
	<input type="hidden" name="hidCreateDate" value="<% = apstrCreateDate %>">
	<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
	<input type="hidden" name="hidPatternCd" value="<% = Request("hidPatternCd") %>">
	<input type="hidden" name="hidPatternDetailListCnt" id="hidPatternDetailListCnt" value="<% = apPatternDetailListCnt %>">
	<input type="hidden" name="hidAddCount" id="hidAddCount" value="0">
	<input type="hidden" name="hidRemoveCount" id="hidRemoveCount" value="0">
	<input type="hidden" name="hidType" value="<% = xType %>">
	<input type="hidden" name="rdoOutputType" value="<% = xOutputType %>">
	<input type="hidden" name="rdoArchiveType" value="<% = xArchiveType %>">
	<input type="hidden" name="chkOutputHeader" value="<% = xOutputHeader %>">
	<input type="hidden" name="rdoTargetUser" value="<% = xTargetUser %>">
	<input type="hidden" name="txtDLPatternName" value="<% = xDLPatternName %>">	
	<input type="hidden" name="txtDLFileName" value="<% = xDLFileName %>">
	<input type="hidden" name="hidViewName" value="<% = xViewName %>">
	<input type="hidden" name="rdoOutSummaryType" value="<% = xOutSummaryType %>">
	<input type="hidden" name="txtManual" value="<% = Request("txtManual") %>">
	<input type="hidden" name="hidExistHeaderData" value="<% = xExistHeaderData %>">
	<input type="hidden" id="hidKeihiKbnDispFlg" name="hidKeihiKbnDispFlg" value="<% = apintKeihiKbnFlg %>">
	<input type="hidden" id="hidShiiresakiDispFlg" name="hidShiiresakiDispFlg" value="<% = apintShiiresakiFlg %>">
	<input type="hidden" id="hidFcOwnerDispFlg"  name="hidFcOwnerDispFlg" value="<% = apintFcOwnerFlg %>"/>
	<input type="hidden" id="hidTenpoDispFlg"  name="hidTenpoDispFlg" value="<% = apintTenpoFlg %>"/>
	<input type="hidden" name="rdoDLOutput" value="<% = Request("rdoDLOutput") %>">
	<input type="hidden" name="hidZipFlg" value="<% = xZipFlg %>">
	<input type="hidden" name="hidTsvFlg" value="<% = xTsvFlg %>">
	<input type="hidden" name="hidBackFlg" value="0">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>
<%
End Sub
%>
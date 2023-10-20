<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message


'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>


<form id="frmDataType" name="frmDataType">
<div id="divDataType" style="height:auto; width:800px;margin-top:20px;">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" >
	<colgroup>
		<col width="140px">
		<col width="260px">
		<col width="140px">
		<col width="260px">
	</colgroup>

	<tr>
	    <td class="cell_header">
	        データ種別
	    </td>
	    <td class="cell_field" colspan="3">
	        <input type="radio" value="<%= P_CON_DATA_MODE_TANAOROSHI%>" name="rdoDataType" id="rdoDataType_Tanaoroshi" >
	        <label for="rdoDataType_Tanaoroshi" id="lblDataType_2">棚卸</label>
	        <input type="radio" value="<%= P_CON_DATA_MODE_FURIKAE%>" name="rdoDataType" id="rdoDataType_Furikae" >
	        <label for="rdoDataType_Furikae" id="lblDataType_3">振替</label>
	        <input type="radio" value="<%= P_CON_DATA_MODE_HAIKI%>" name="rdoDataType" id="rdoDataType_Haiki" >
	        <label for="rdoDataType_Haiki" id="lblDataType_4">廃棄</label>
	        <input type="radio" value="<%= P_CON_DATA_MODE_HANSEIHIN%>" name="rdoDataType" id="rdoDataType_Hanseihin" >
	        <label for="rdoDataType_Hanseihin" id="lblDataType_5">半製品生産</label>			
	        <input type="radio" value="<%= P_CON_DATA_MODE_URIAGE%>" name="rdoDataType" id="rdoDataType_Uriage" >
	        <label for="rdoDataType_Uriage" id="lblDataType_6">売上出庫</label>		
	        <input type="radio" value="<%= P_CON_DATA_MODE_ZAIKO%>" name="rdoDataType" id="rdoDataType_Zaiko" >
	        <label for="rdoDataType_Zaiko" id="lblDataType_1">在庫</label>						    
	    </td>
	</tr>
	</table>

</div>
</form>
<%

'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<form id="frmConfig" name="frmConfig" action="./default.asp" method="POST" target="_self" onsubmit="return false">
<div id="divMeisai" style="height:auto; width:800px;">
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = Request("hidShoriMode") %>"/>
	<input type="hidden" id="hidDataType" name="hidDataType" value="<% = Request("hidDataType") %>"/>
</div>

</form>

<%


'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

End Sub

Sub asCreateHtml_BackToSelect()
'************************************************************************
'*  関数名      : Sub asCreateHtml_BackToSelect()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************

'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message


'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>


<form id="frmDataType" name="frmDataType">
<div id="divDataType" style="height:auto; width:800px;margin-top:20px;">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" >
	<colgroup>
		<col width="140px">
		<col width="260px">
		<col width="140px">
		<col width="260px">
	</colgroup>

	<tr>
	    <td class="cell_header">
	        データ種別
	    </td>
	    <td class="cell_field" colspan="3">
	        <input type="radio" value="2" name="rdoDataType" id="rdoDataType_2" <% =cfCompareToChecked(2,Cint(Request("hidDataType")))%>>
	        <label for="rdoDataType_2" id="lblDataType_2">棚卸</label>
	        <input type="radio" value="3" name="rdoDataType" id="rdoDataType_3" <% =cfCompareToChecked(3,Cint(Request("hidDataType")))%>>
	        <label for="rdoDataType_3" id="lblDataType_3">振替</label>
	        <input type="radio" value="4" name="rdoDataType" id="rdoDataType_4" <% =cfCompareToChecked(4,Cint(Request("hidDataType")))%>>
	        <label for="rdoDataType_4" id="lblDataType_4">廃棄</label>
	        <input type="radio" value="5" name="rdoDataType" id="rdoDataType_5" <% =cfCompareToChecked(5,Cint(Request("hidDataType")))%>>
	        <label for="rdoDataType_5" id="lblDataType_5">半製品生産</label>			
	        <input type="radio" value="6" name="rdoDataType" id="rdoDataType_6" <% =cfCompareToChecked(6,Cint(Request("hidDataType")))%>>
	        <label for="rdoDataType_6" id="lblDataType_6">売上出庫</label>		
	        <input type="radio" value="1" name="rdoDataType" id="rdoDataType_1" <% =cfCompareToChecked(1,Cint(Request("hidDataType")))%>>
	        <label for="rdoDataType_1" id="lblDataType_1">在庫</label>						    
	    </td>
	</tr>
	</table>

</div>
</form>

<%

'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<form id="frmConfig" name="frmConfig" action="./default.asp" method="POST" target="_self" onsubmit="return false">
<div id="divMeisai" style="height:auto;">
<%

	Call asCreateChushutsuConfigHtml(P_CON_DISPLAY_BACK)
 %>

</div>

</form>
<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>
<div id="idUploadHistoryLayer" class="PopupWrapper" style="width: 650px;">
	<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" title="閉じる" class="img_button img_right PopupCloser">
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">定期出力実行履歴</div>
		</div>
	</div>
	<div id="idUploadHistoryLayerMeisai" style="margin-top: 10px;">
	</div>
</div>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

End Sub

Sub asCreateChushutsuConfigHtml(ByVal vDisplayMode)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 23.7.31   V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
	Dim xOpenRecipe
	Dim xDLFileName
	Dim xArchiveType
	Dim xDateKbn
	Dim xSelectKigyo		'[M_在庫DL_検索条件_選択地区].[選択企業CD]
	Dim xSelectChiku		'[M_在庫DL_検索条件_選択地区].[選択地区CD]
	Dim xSelectGyotai		'[M_在庫DL_検索条件_選択業態].[選択業態CD]	
	Dim xSelectTenpo		'[M_在庫DL_検索条件_選択店舗].[選択店舗CD]
	Dim xSelectBumon		'[M_在庫DL_検索条件_選択部門].[選択部門CD]
	Dim xSelectMotoChiku	'[M_在庫DL_検索条件_選択地区].[選択地区CD](振替元地区)
	Dim xSelectSakiChiku	'[M_在庫DL_検索条件_選択地区].[選択地区CD](振替先地区)
	Dim xSelectMotoGyotai	'[M_在庫DL_検索条件_選択業態].[選択業態CD](振替元業態)
	Dim xSelectSakiGyotai	'[M_在庫DL_検索条件_選択業態].[選択業態CD](振替先業態)	
	Dim xSelectMotoTenpo	'[M_在庫DL_検索条件_選択店舗].[選択店舗CD](振替元店舗)
	Dim xSelectSakiTenpo	'[M_在庫DL_検索条件_選択店舗].[選択店舗CD](振替先店舗)		
	Dim xSelectMotoBumon	'[M_在庫DL_検索条件_選択部門].[選択部門CD](振替元部門)
	Dim xSelectSakiBumon	'[M_在庫DL_検索条件_選択部門].[選択部門CD](振替先部門)	
	Dim xSelectMotoKamoku	'[M_在庫DL_検索条件_選択科目].[選択科目CD](振替元科目)
	Dim xSelectSakiKamoku	'[M_在庫DL_検索条件_選択科目].[選択科目CD](振替先科目)
	Dim xSelectMenuGroup	'[M_在庫DL_検索条件_選択メニューグループ].[選択メニューグループCD]
	Dim xSelectMenuBumon	'[M_在庫DL_検索条件_選択メニュー部門].[選択メニュー部門CD]
	Dim xSelectMenuBunrui1	'[M_在庫DL_検索条件_選択メニュー分類].[選択メニュー分類CD](分類1)
	Dim xSelectMenuBunrui2	'[M_在庫DL_検索条件_選択メニュー分類].[選択メニュー分類CD](分類2)
	Dim xSelectDaiBunrui	'[M_在庫DL_検索条件_選択大分類].[選択大分類CD]
	Dim xSelectChuBunrui	'[M_在庫DL_検索条件_選択中分類].[選択中分類CD]
	Dim xTenpoReverse		'[M_在庫DL_検索条件].[店舗条件反転フラグ_通常]
	Dim xMotoTenpoReverse	'[M_在庫DL_検索条件].[店舗条件反転フラグ_振替元]
	Dim xSakiTenpoReverse	'[M_在庫DL_検索条件].[店舗条件反転フラグ_振替先]
	Dim xFurikaeKubun
	Dim xHaikiKubun
	Dim xMenuCodeKubun
	Dim xMenuCodeFrom
	Dim xMenuCodeTo
	Dim xMenuCodeMulti
	Dim xMenuName
	Dim xChushutsuKubun
	Dim xShokuzaiCodeKubun
	Dim xShokuzaiCodeFrom
	Dim xShokuzaiCodeTo
	Dim xShokuzaiCodeMulti	
	Dim xShokuzaiName
	Dim xHanseihinKubun
	Dim xJissekiZeroExcept
	Dim xIdx
	If apintDataType = Empty Then
		apintDataType = Cint(Request("hidDataType"))
	End If
	apintFcMode = Cint(Right(SESSION("PROCID"),1))
	If vDisplayMode <> P_CON_DISPLAY_PERIOD_OFF Then
		If Request("hidDateKbn") <> "" Then
			xDateKbn					= Request("hidDateKbn")
			If apintDataType = P_CON_DATA_MODE_ZAIKO Then
				apdateTargetDateFrom		= cfNullToDefault(Request("hidDLTargetDateFrom"),cfSetDateTime())
			Else
				apdateTargetDateFrom		= cfNullToDefault(Request("hidDLTargetDateFrom"),cfSetDateTime())
				apdateTargetDateTo			= cfNullToDefault(Request("hidDLTargetDateTo"),cfSetDateTime())
			End If
		Else
			If apintDataType = P_CON_DATA_MODE_ZAIKO Then
				xDateKbn = 1
				apdateTargetDateFrom		= cfNullToDefault(afGetZaikoShime(false),cfSetDatetime())
			Else
				xDateKbn = 3
				apdateTargetDateFrom		= cfNullToDefault(afGetZaikoKikan(1,false),cfSetDatetime())
				apdateTargetDateTo			= cfNullToDefault(Format(dateadd("d", -1, Format(dateadd("m", 1, afGetZaikoKikan(1,false)),"yyyy/mm/dd")),"yyyy/mm/dd"),cfSetDatetime())
			End If
		End If
	End If
	If apSearchConfigListFlg = 0 Then
		xSelectChiku				= 0
		xSelectGyotai				= 0
		xSelectTenpo				= 0
		xSelectBumon				= 0
		xSelectMotoChiku			= 0
		xSelectSakiChiku			= 0
		xSelectMotoGyotai			= 0
		xSelectSakiGyotai			= 0
		xSelectMotoTenpo			= 0
		xSelectSakiTenpo			= 0
		xSelectMotoBumon			= 0
		xSelectSakiBumon			= 0
		xSelectMotoKamoku			= 0
		xSelectSakiKamoku			= 0
		xSelectMenuGroup			= 0
		xSelectMenuBumon			= 0
		xSelectMenuBunrui1			= 0
		xSelectMenuBunrui2			= 0
		xSelectDaiBunrui			= 0
		xSelectChuBunrui			= 0
		xTenpoReverse				= 0
		xMotoTenpoReverse			= 0
		xSakiTenpoReverse			= 0
		xFurikaeKubun				= 0
		xHaikiKubun					= 0
		xMenuCodeKubun				= 1
		xMenuCodeFrom				= ""
		xMenuCodeTo					= ""
		xMenuCodeMulti				= ""
		xMenuName					= ""
		xChushutsuKubun				= 1
		xShokuzaiCodeKubun			= 1
		xShokuzaiCodeFrom			= ""
		xShokuzaiCodeTo				= ""
		xShokuzaiName				= ""
		xHanseihinKubun				= 0
		xJissekiZeroExcept			= 0

	Else
		If vDisplayMode = P_CON_DISPLAY_PERIOD_ON Then
			If apintDataType = P_CON_DATA_MODE_URIAGE Then
				xOpenRecipe				= cfNullToDefault(aparrDownloadPatternTbl(4,apintPatternCd_Idx),1)
			Else
				xOpenRecipe					= cfNullToZero(aparrDownloadPatternTbl(4,apintPatternCd_Idx))
			End If
			xArchiveType				= cfNullToDefault(aparrDownloadPatternTbl(3,apintPatternCd_Idx),1)
		ElseIf vDisplayMode = P_CON_DISPLAY_BACK Then
			xOpenRecipe  = Request("hidOpenRecipe")
			xDLFileName  = Request("hidDLFileName")
			xArchiveType = Request("hidArchiveType")
			apintPatternCd_Idx = Request("hidPatternCd_Idx")
		End If
		xSelectChiku				= cfNullToZero(apSearchConfigListTbl(0,0))
		xSelectGyotai				= cfNullToZero(apSearchConfigListTbl(1,0))
		xSelectTenpo				= cfNullToZero(apSearchConfigListTbl(2,0))
		xSelectBumon				= cfNullToZero(apSearchConfigListTbl(3,0))
		xSelectMotoChiku			= cfNullToZero(apSearchConfigListTbl(4,0))
		xSelectSakiChiku			= cfNullToZero(apSearchConfigListTbl(5,0))
		xSelectMotoGyotai			= cfNullToZero(apSearchConfigListTbl(6,0))
		xSelectSakiGyotai			= cfNullToZero(apSearchConfigListTbl(7,0))
		xSelectMotoTenpo			= cfNullToZero(apSearchConfigListTbl(8,0))
		xSelectSakiTenpo			= cfNullToZero(apSearchConfigListTbl(9,0))
		xSelectMotoBumon			= cfNullToZero(apSearchConfigListTbl(10,0))
		xSelectSakiBumon			= cfNullToZero(apSearchConfigListTbl(11,0))
		xSelectMotoKamoku			= cfNullToZero(apSearchConfigListTbl(12,0))
		xSelectSakiKamoku			= cfNullToZero(apSearchConfigListTbl(13,0))
		xSelectMenuGroup			= cfNullToZero(apSearchConfigListTbl(14,0))
		xSelectMenuBumon			= cfNullToZero(apSearchConfigListTbl(15,0))
		xSelectMenuBunrui1			= cfNullToZero(apSearchConfigListTbl(16,0))
		xSelectMenuBunrui2			= cfNullToZero(apSearchConfigListTbl(17,0))
		xSelectDaiBunrui			= cfNullToZero(apSearchConfigListTbl(18,0))
		xSelectChuBunrui			= cfNullToZero(apSearchConfigListTbl(19,0))
		xTenpoReverse				= cfNullToZero(apSearchConfigListTbl(20,0))
		xMotoTenpoReverse			= cfNullToZero(apSearchConfigListTbl(21,0))
		xSakiTenpoReverse			= cfNullToZero(apSearchConfigListTbl(22,0))
		xFurikaeKubun				= cfNullToZero(apSearchConfigListTbl(23,0))
		xHaikiKubun					= cfNullToZero(apSearchConfigListTbl(24,0))
		xMenuCodeKubun				= cfIIF(cfNullToZero(apSearchConfigListTbl(25,0)) = "0","1",apSearchConfigListTbl(25,0))
		xMenuCodeFrom				= apSearchConfigListTbl(26,0)
		xMenuCodeTo					= apSearchConfigListTbl(27,0)
		xMenuName					= apSearchConfigListTbl(28,0)
		xChushutsuKubun				= apSearchConfigListTbl(29,0)
		xShokuzaiCodeKubun			= cfIIF(apSearchConfigListTbl(30,0) = "0","1",apSearchConfigListTbl(30,0))
		xShokuzaiCodeFrom			= apSearchConfigListTbl(31,0)
		xShokuzaiCodeTo				= apSearchConfigListTbl(32,0)
		xShokuzaiName				= apSearchConfigListTbl(33,0)
		xHanseihinKubun				= apSearchConfigListTbl(34,0)
		xMenuCodeMulti				= cfNullToDefault(apSearchConfigListTbl(35,0),"")
		xShokuzaiCodeMulti			= cfNullToDefault(apSearchConfigListTbl(36,0),"")
		xSelectKigyo				= cfNullToZero(apSearchConfigListTbl(37,0))
		xJissekiZeroExcept			= cfNullToZero(apSearchConfigListTbl(38,0))
		
	End If
		
%>

<div id="divDownloadConfig" style="height:auto; width:800px">
	<%If apintPatternMode = 0 Then %>
	<table  class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px;width:800px;">
	<colgroup>
		<col width="140px">
		<col width="260px">
		<col width="140px">
		<col width="260px">
	</colgroup>	
	<tr>
		<td class="cell_header cell_center" colspan = "4">
			ダウンロードファイル指定
		</td>
	</tr>	
	<tr>
		<td class="cell_header">
			ダウンロードパターン
		</td>
		<td class="cell_field" colspan="3">
			<select id="selDownLoadPattern" name="selDownLoadPattern" style="width:640px" onchange="asChangeDownloadPattern(this.value);">
			<% Call csMakeTblList(aparrDownloadPatternTbl, aparrDownloadPatternCnt, 0, 1, apintPatternCd) %>
			</select>
		</td>
	</tr>
	<%If apintDataType <> P_CON_DATA_MODE_TANAOROSHI And apintDataType <> P_CON_DATA_MODE_ZAIKO Then %>
	<tr>
		<td class="cell_header">
			レシピ展開
		</td>
		<td class="cell_field" colspan="3">
			<%If apintDataType <> P_CON_DATA_MODE_URIAGE Then%>
			<input type="radio" value="<%=P_CON_RECIPE_KBN_OFF %>" name="rdoOpenRecipe" id="rdoOpenRecipe_Off" <% =cfCompareToChecked(P_CON_RECIPE_KBN_OFF,xOpenRecipe)%>>
			<label for="rdoOpenRecipe_Off" id="lblOpenRecipe_<%=P_CON_RECIPE_KBN_OFF %>">展開しない</label>
			<%End If %>
			<input type="radio" value="<%=P_CON_RECIPE_KBN_ON %>" name="rdoOpenRecipe" id="rdoOpenRecipe_On" <% =cfCompareToChecked(P_CON_RECIPE_KBN_ON,xOpenRecipe)%>>
			<label for="rdoOpenRecipe_On" id="lblOpenRecipe_<%=P_CON_RECIPE_KBN_ON %>">展開する</label>
			<input type="radio" value="<%=P_CON_RECIPE_KBN_ON_ALL %>" name="rdoOpenRecipe" id="rdoOpenRecipe_OnAll" <% =cfCompareToChecked(P_CON_RECIPE_KBN_ON_ALL,xOpenRecipe)%>>
			<label for="rdoOpenRecipe_OnAll" id="lblOpenRecipe_<%=P_CON_RECIPE_KBN_ON_ALL %>">展開する(自動生産半製品を展開)</label>			
		</td>
	</tr>
	<%End If %>		
	<tr>
		<td class="cell_header">
			ダウンロードファイル名
		</td>
		<td class="cell_field" colspan="3">
            <input type="text" name="txtDLFileName" id="txtDLFileName" size="30" maxlength="50" value="<%=xDLFileName %>"/>
            <label>(<%=aparrDownloadPatternTbl(2,apintPatternCd_Idx) %>)</label>
		</td>
	</tr>
	<tr>
		<td class="cell_header">
			圧縮形式
		</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="<%=P_CON_PRESS_CAB %>" name="rdoPressFormat" id="rdoPressFormat_Cab" <% =cfCompareToChecked(P_CON_PRESS_CAB,xArchiveType)%>>
			<label for="rdoPressFormat_Cab" id="lblPressFormat_<%=P_CON_PRESS_CAB %>">CAB形式</label>
			<input type="radio" value="<%=P_CON_PRESS_ZIP %>" name="rdoPressFormat" id="rdoPressFormat_Zip" style="display:none" <% =cfCompareToChecked(P_CON_PRESS_ZIP,xArchiveType)%>>
			<label for="rdoPressFormat_Zip" id="lblPressFormat_<%=P_CON_PRESS_ZIP %>" style="display:none">ZIP形式</label>			
			<input type="radio" value="<%=P_CON_PRESS_OFF %>" name="rdoPressFormat" id="rdoPressFormat_Off" <% =cfCompareToChecked(P_CON_PRESS_OFF,xArchiveType)%>>
			<label for="rdoPressFormat_Off" id="lblPressFormat_<%=P_CON_PRESS_OFF %>">非圧縮</label>			
		</td>
	</tr>
	</table>
	<%End If %>
	
    <div id="divDownloadOption" style="width:800px;">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border" style="margin-top:10px">
		<colgroup>
			<col width="140px">
			<col width="260px">
			<col width="140px">
			<col width="260px">
		</colgroup>
		<tr>
			<td class="cell_header cell_center" colspan = "4">
				ダウンロードデータ抽出条件
			</td>
		</tr>
		<%If vDisplayMode <> P_CON_DISPLAY_PERIOD_OFF Then %>	
		<tr>
			<td class="cell_header" rowspan="2">
				対象期間
			</td>
			<td class="cell_field" colspan="3">
				<% If apintDataType = P_CON_DATA_MODE_ZAIKO Then %>
				<input type="radio" value="1" name="rdoDateMode" id="rdoDateMode_1" <% =cfCompareToChecked(1,xDateKbn)%>/>
				<label for="rdoDateMode_1">単月指定</label>
				<% Else %>
				<input type="radio" value="1" name="rdoDateMode" id="rdoDateMode_1"  <% =cfCompareToChecked(1,xDateKbn)%>/>
				<label for="rdoDateMode_1">単月指定</label>				
				<input type="radio" value="2" name="rdoDateMode" id="rdoDateMode_2"  <% =cfCompareToChecked(2,xDateKbn)%>/>
				<label for="rdoDateMode_2">単日指定</label>
				<input type="radio" value="3" name="rdoDateMode" id="rdoDateMode_3"  <% =cfCompareToChecked(3,xDateKbn)%>/>
				<label for="rdoDateMode_3">日範囲指定</label>				
				<% End If%>
			</td>
		</tr>
		<tr>
			<td class="cell_field" colspan="3">
				<div id="divYearFrom"  style="float:left;" >
	            <% If apstrComType = CON_ASPIT Then %>
    	        <input type="text"  id="dateTargetDateFrom_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
    	            maxlength="4"  value="<%=cfYear(apdateTargetDateFrom) %>">年
	            <% Else %>
				<select id="dateTargetDateFrom_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTargetDateFrom), NULL) %>
				</select>年
		        <% End If %>	
		        </div>			
				<div id="divDate" style="float:left;">
				<select id="dateTargetDateFrom_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTargetDateFrom), NULL) %>
				</select>月				
				</div>
				<div id="divDateFrom" style="float:left;">
				<select id="dateTargetDateFrom_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTargetDateFrom), NULL) %>
				</select>日
				<span id="dateTargetDateFrom_W">　</span>
				<img name="imgUpdateDateFrom_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
			　	</div>
			　	<div id="divDateTo" style="float:left;">
			　	  ～　
	            <% If apstrComType = CON_ASPIT Then %>
    	        <input type="text"  id="dateTargetDateTo_Y" aspitdate="true"  class="txtNum4" style="vertical-align:middle;" 
    	            maxlength="4"  value="<%=cfYear(apdateTargetDateTo) %>">年
	            <% Else %>
				<select id="dateTargetDateTo_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateTargetDateTo), NULL) %>
				</select>年
		        <% End If %>
				<select id="dateTargetDateTo_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apdateTargetDateTo), NULL) %>
				</select>月
				<select id="dateTargetDateTo_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apdateTargetDateTo), NULL) %>
				</select>日
				<span id="dateTargetDateTo_W">　</span>
				<img name="imgUpdateDateTo_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
				</div>
			</td>		
		</tr>
		<%End If %>	

	    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Or apintFcMode = G_CON_FC_MODE_SVR Then %>
	    <tr>
		    <td class="cell_header">
			    企業
		    </td>
		    <td class="cell_field" style="padding: 3px;" colspan="3">

			    <select id="idKigyoSelector" name="selKigyo" class="sel_100per" onchange="asChangeZaikoControl(this);">
			    </select>
			    <input type="hidden" id="idKigyoSelector_InitValue"    value="<% = xSelectKigyo %>">
			    <input type="hidden" id="idKigyoSelector_FlagNoSelect" value="1">
			    <input type="hidden" id="idKigyoSelector_DataFilterKubun" value="2">
		    </td>
	    </tr>	
	    <% End If %>

	    <%If apintDataType <> P_CON_DATA_MODE_FURIKAE Then%>
	    <tr>
		    <%If Trim(Session("wk_ComType")) <> CON_TENPO Then%>    
		    <td class="cell_header" >
			    地区
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idChikuSelector" name="selChiku" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idChikuSelector_InitValue"     value="<% = xSelectChiku %>">
			    <input type="hidden" id="idChikuSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU %>">
			    <input type="hidden" id="idChikuSelector_IdKigyoSelect" value="idKigyoSelector">
			    
		    </td>	
		    <td class="cell_header">
		        業態
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idGyotaiSelector" name="selGyotai" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idGyotaiSelector_InitValue"     value="<% = xSelectGyotai %>">
			    <input type="hidden" id="idGyotaiSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>">
			    <input type="hidden" id="idGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">					
		    </td>
	    </tr>
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener">
			    店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idTenpoSelector_InitValue"         value="<% = xSelectTenpo %>">
			    <input type="hidden" id="idTenpoSelector_FlagNoSelect"      value="1">
			    <input type="hidden" id="idTenpoSelector_ValueType"         value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <input type="hidden" id="idTenpoSelector_IdKigyoSelect"     value="idKigyoSelector">
			    
			    <input type="checkbox" id="chkSelectTenpo_Reverse" name="chkSelectTenpo_Reverse" value="1" <% =cfCompareToChecked(1,xTenpoReverse)%>>
			    <label for="chkSelectTenpo_Reverse" >選択店舗以外を抽出</label>
		    </td>
		    <%End If %>
		    <td class="cell_header" >
		        部門
		    </td>
		    <%If apintDataType = P_CON_DATA_MODE_HAIKI Or apintDataType = P_CON_DATA_MODE_URIAGE Then %>
		    <td class="cell_field cell_select_field" colspan="3">
		    <%Else %>
		    <td class="cell_field cell_select_field">
		    <%End If %>
			    <select id="idBumonSelector" name="selBumon" class="sel_100per" size="5" multiple="multiple">
			    </select>
			    <input type="hidden" id="idBumonSelector_InitValue"     value="<% = xSelectBumon %>">
			    <input type="hidden" id="idBumonSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idBumonSelector_EnableNoConfig"  value="<% cwStr(cfIIf(apintTanaoroshiJisshiKbn = "1", 0, 1)) %>">
			    <input type="hidden" id="idBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>">
			    <input type="hidden" id="idBumonSelector_IdKigyoSelect" value="idKigyoSelector">				
		    </td>	
	    </tr>	
		<%End If %>	
		<%If apintDataType = P_CON_DATA_MODE_FURIKAE Then %>	      
	    <tr>
		    <td class="cell_header" >
			    振替元地区
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idMotoChikuSelector" name="selMotoChiku" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idMotoChikuSelector_InitValue"     value="<% = xSelectMotoChiku %>">
			    <input type="hidden" id="idMotoChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU %>">
			    <input type="hidden" id="idMotoChikuSelector_IdKigyoSelect" value="idKigyoSelector">
		    </td>	
		    <td class="cell_header" >
		        振替先地区
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idSakiChikuSelector" name="selSakiChiku" class="sel_100per" size="4" multiple="multiple">
			    </select>	
			    <input type="hidden" id="idSakiChikuSelector_InitValue"     value="<% = xSelectSakiChiku %>">
			    <input type="hidden" id="idSakiChikuSelector_ValueType"     value="<% = G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU %>">
			    <input type="hidden" id="idSakiChikuSelector_IdKigyoSelect" value="idKigyoSelector">
		    </td>	
	    </tr>
	    <tr>
		    <td class="cell_header" >
			    振替元業態
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idMotoGyotaiSelector" name="selMotoGyotai" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idMotoGyotaiSelector_InitValue"     value="<% = xSelectMotoGyotai %>">
			    <input type="hidden" id="idMotoGyotaiSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idMotoGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>">
			    <input type="hidden" id="idMotoGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">
		    </td>	
		    <td class="cell_header" >
		        振替先業態
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idSakiGyotaiSelector" name="selSakiGyotai" class="sel_100per" size="4" multiple="multiple">
			    </select>		
			    <input type="hidden" id="idSakiGyotaiSelector_InitValue"     value="<% = xSelectSakiGyotai %>">
			    <input type="hidden" id="idSakiGyotaiSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idSakiGyotaiSelector_ValueType"     value="<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>">
			    <input type="hidden" id="idSakiGyotaiSelector_IdKigyoSelect" value="idKigyoSelector">			
		    </td>	
	    </tr>	
	    <tr>
		    <td class="cell_header_search TenpoSearchAreaOpener" >
			    振替元店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idMotoTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />			    
		    </td>
		    <td class="cell_field cell_select_field">		
			    <select id="idMotoTenpoSelector" name="selMotoTenpo" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idMotoTenpoSelector_InitValue"     value="<% = xSelectMotoTenpo %>">
			    <input type="hidden" id="idMotoTenpoSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idMotoTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <input type="hidden" id="idMotoTenpoSelector_IdKigyoSelect" value="idKigyoSelector">
			    <input type="checkbox" id="chkSelectMotoTenpo_Reverse" name="chkSelectMotoTenpo_Reverse" value="1" <% =cfCompareToChecked(1,xMotoTenpoReverse)%>>
			    <label for="chkSelectMotoTenpo_Reverse" >選択店舗以外を抽出</label>
		    </td>	
		    <td class="cell_header_search TenpoSearchAreaOpener" >
		        振替先店舗
			    <img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			    <input type="hidden" class="Id_SelectBox" value="idSakiTenpoSelector" />
			    <input type="hidden" class="LayerTop" value="" />
			    <input type="hidden" class="LayerLeft" value="350" />		
		    </td>
		    <td class="cell_field cell_select_field">		
			    <select id="idSakiTenpoSelector" name="selSakiTenpo" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idSakiTenpoSelector_InitValue"     value="<% = xSelectSakiTenpo %>">
			    <input type="hidden" id="idSakiTenpoSelector_FlagNoSelect"  value="1">
			    <input type="hidden" id="idSakiTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">
			    <input type="hidden" id="idSakiTenpoSelector_IdKigyoSelect" value="idKigyoSelector">	
			    <input type="checkbox" id="chkSelectSakiTenpo_Reverse" name="chkSelectSakiTenpo_Reverse" value="1" <% =cfCompareToChecked(1,xSakiTenpoReverse)%>>
			    <label for="chkSelectSakiTenpo_Reverse" >選択店舗以外を抽出</label>			    	
		    </td>
	    </tr>	
	    <tr>
		    <td class="cell_header" >
			    振替元部門
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idMotoBumonSelector" name="selMotoBumon" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idMotoBumonSelector_InitValue"     value="<% = xSelectMotoBumon %>">
			    <input type="hidden" id="idMotoBumonSelector_EnableNoConfig"  value="<% cwStr(cfIIf(apintTanaoroshiJisshiKbn = "1", 0, 1)) %>">
			    <input type="hidden" id="idMotoBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>">
			    <input type="hidden" id="idMotoBumonSelector_IdKigyoSelect" value="idKigyoSelector">	
		    </td>	
		    <td class="cell_header" >
		        振替先部門
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idSakiBumonSelector" name="selSakiBumon" class="sel_100per" size="4" multiple="multiple">
			    </select>	
			    <input type="hidden" id="idSakiBumonSelector_InitValue"     value="<% = xSelectSakiBumon %>">
			    <input type="hidden" id="idSakiBumonSelector_EnableNoConfig"  value="<% cwStr(cfIIf(apintTanaoroshiJisshiKbn = "1", 0, 1)) %>">
			    <input type="hidden" id="idSakiBumonSelector_ValueType"     value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>">
			    <input type="hidden" id="idSakiBumonSelector_IdKigyoSelect" value="idKigyoSelector">	
		    </td>	
	    </tr>	
	    <tr>
		    <td class="cell_header" >
			    振替元科目
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idMotoKamokuSelector" name="selMotoKamoku" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idMotoKamokuSelector_InitValue"     value="<% = xSelectMotoKamoku %>">
			    <input type="hidden" id="idMotoKamokuSelector_ValueType"     value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU %>">
				<input type="hidden" id="idMotoKamokuSelector_IdKigyoSelect" value="idKigyoSelector">	
		    </td>	
		    <td class="cell_header" >
		        振替先科目
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idSakiKamokuSelector" name="selSakiKamoku" class="sel_100per" size="4" multiple="multiple">
			    </select>		
			    <input type="hidden" id="idSakiKamokuSelector_InitValue"     value="<% = xSelectSakiKamoku %>">
			    <input type="hidden" id="idSakiKamokuSelector_ValueType"     value="<% = G_CON_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU %>">
				<input type="hidden" id="idSakiKamokuSelector_IdKigyoSelect" value="idKigyoSelector">	
		    </td>	
	    </tr>					
		<%End If %>

	    <%If apintDataType = P_CON_DATA_MODE_FURIKAE Then %>
	    <tr>
	        <td class="cell_header">
	            振替区分
	        </td>
	        <td class="cell_field" colspan="3">
				<input type="radio" id="FurikaeKubun_All" name="FurikaeKubun" value="<% = P_CON_FURIKAE_KBN_ALL %>" <% =cfCompareToChecked(P_CON_FURIKAE_KBN_ALL,xFurikaeKubun)%>/>
	            <label for = "FurikaeKubun_All" id="lblFurikaeKubun_<%=P_CON_FURIKAE_KBN_ALL %>">
	                全て
	            </label>	        
	            <input type="radio" id="FurikaeKubun_Auto" name="FurikaeKubun" value="<% = P_CON_FURIKAE_KBN_MENU %>" <% =cfCompareToChecked(P_CON_FURIKAE_KBN_MENU,xFurikaeKubun)%>/>
	            <label for = "FurikaeKubun_Auto" id="lblFurikaeKubun_<%=P_CON_FURIKAE_KBN_MENU %>">
	                ﾒﾆｭｰ振替のみ
	            </label>
	            <input type="radio" id="FurikaeKubun_Old" name="FurikaeKubun"value="<% = P_CON_FURIKAE_KBN_SHOKUZAI %>" <% =cfCompareToChecked(P_CON_FURIKAE_KBN_SHOKUZAI,xFurikaeKubun)%>/>
                <label for = "FurikaeKubun_Old" id="lblFurikaeKubun_<%=P_CON_FURIKAE_KBN_SHOKUZAI %>">
                    食材・半製品振替のみ
	            </label>	    
	        </td>
	    </tr>
		<%End If %>
		<%If apintDataType = P_CON_DATA_MODE_HAIKI Then %>
	    <tr>
	        <td class="cell_header">
	            廃棄区分
	        </td>
	        <td class="cell_field" colspan="3">
				<input type="radio" id="HaikiKubun_All" name="HaikiKubun" value="<% = P_CON_HAIKI_KBN_ALL %>" <% =cfCompareToChecked(P_CON_HAIKI_KBN_ALL,xHaikiKubun)%>/>
	            <label for = "HaikiKubun_All" id="lblHaikiKubun_<%=P_CON_HAIKI_KBN_ALL %>">
	                全て
	            </label>	        
	            <input type="radio" id="HaikiKubun_Menu" name="HaikiKubun" value="<% = P_CON_HAIKI_KBN_MENU %>" <% =cfCompareToChecked(P_CON_HAIKI_KBN_MENU,xHaikiKubun)%>/>
	            <label for = "HaikiKubun_Menu" id="lblHaikiKubun_<%=P_CON_HAIKI_KBN_MENU %>">
	                ﾒﾆｭｰ廃棄のみ
	            </label>
	            <input type="radio" id="HaikiKubun_Shokuzai" name="HaikiKubun" value="<% = P_CON_HAIKI_KBN_SHOKUZAI %>" <% =cfCompareToChecked(P_CON_HAIKI_KBN_SHOKUZAI,xHaikiKubun)%>/>
                <label for = "HaikiKubun_Shokuzai" id="lblHaikiKubun_<%=P_CON_HAIKI_KBN_SHOKUZAI %>">
                    食材・半製品廃棄のみ
	            </label>	    
	        </td>
	    </tr> 	    
	    <%End If %>
	    <%If apintDataType = P_CON_DATA_MODE_FURIKAE Or apintDataType = P_CON_DATA_MODE_HAIKI Or apintDataType = P_CON_DATA_MODE_URIAGE Then %>
	    <tr>
		    <td class="cell_header" >
			    メニューグループ
		    </td>
		    <td class="cell_field cell_select_field" style="padding: 3px;">
			    <select id="idMenuGroupSelector" name="selMenuGroup" class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idMenuGroupSelector_InitValue"    value="<% = xSelectMenuGroup %>">
			    <input type="hidden" id="idMenuGroupSelector_FlagNoSelect" value="1">
			    <input type="hidden" id="idMenuGroupSelector_ValueType"    value="<% = G_CON_MENU_GROUP_SELECT_VALUE_TYPE_NAME %>">
			    <input type="hidden" id="idMenuGroupSelector_IdKigyoSelect" value="idKigyoSelector">
		    </td>
		    <td class="cell_header" >
		        メニュー部門
		    </td>
		    <td>
			    <select id="idMenuBumonSelector" name="selMenuBumon" class="sel_100per" size="4" multiple="multiple">
			    </select>		
			    <input type="hidden" id="idMenuBumonSelector_InitValue"    value="<% = xSelectMenuBumon %>">
			    <input type="hidden" id="idMenuBumonSelector_FlagNoSelect" value="1">
			    <input type="hidden" id="idMenuBumonSelector_ValueType"    value="<% = G_CON_MENU_BUMON_SELECT_VALUE_TYPE_NAME %>">
				<input type="hidden" id="idMenuBumonSelector_GyotaiTenpoKubun"    value="<% = G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION %>">
				<input type="hidden" id="idMenuBumonSelector_IdKigyoSelect" value="idKigyoSelector">
		    </td>	
	    </tr>	
	    <tr>
		    <td class="cell_header" >
			    メニュー分類1
		    </td>
		    <td class="cell_field cell_select_field">
			    <select id="idMenuBunrui1Selector" name="idMenuBunrui1Selector"  class="sel_100per" size="4" multiple="multiple">
			    </select>
			    <input type="hidden" id="idMenuBunrui1Selector_InitValue"    value="<% = xSelectMenuBunrui1 %>">
			    <input type="hidden" id="idMenuBunrui1Selector_FlagNoSelect" value="1">
			    <input type="hidden" id="idMenuBunrui1Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_CODE %>">
			    <input type="hidden" id="idMenuBunrui1Selector_IdKigyoSelect" value="idKigyoSelector">
		    </td>	
		    <td class="cell_header" >
		        メニュー分類2
		    </td>
		    <td>
			    <select id="idMenuBunrui2Selector" name="idMenuBunrui2Selector" class="sel_100per" size="4" multiple="multiple">
			    </select>	
			    <input type="hidden" id="idMenuBunrui2Selector_InitValue"    value="<% = xSelectMenuBunrui2 %>">
			    <input type="hidden" id="idMenuBunrui2Selector_FlagNoSelect" value="1">
			    <input type="hidden" id="idMenuBunrui2Selector_ValueType"    value="<% = G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_CODE %>">
			    <input type="hidden" id="idMenuBunrui2Selector_IdKigyoSelect" value="idKigyoSelector">	
		    </td>	
	    </tr>					
	    <tr>
	        <td class="cell_header">
	            メニューコード
	        </td>
	        <td class="cell_field" colspan="3">
	            <input type="text" id="txtMenuCodeFrom" name="txtMenuCodeFrom" style="ime-mode: disabled;" size="25" maxlength ="20" value="<%=xMenuCodeFrom %>"/>
	            <textarea id="txtMenuCodeMulti" name="txtMenuCodeMulti" style="ime-mode: disabled;" rows="3" cols="16" ><%=Replace(xMenuCodeMulti,",",vbCrLf) %></textarea>
	            ～
	            <input type="text" id="txtMenuCodeTo" name="txtMenuCodeTo" style="ime-mode: disabled;" size="25" maxlength ="20" value="<%=xMenuCodeTo %>"/> 
			    <input type="radio" value="<% = P_CON_MENU_CODE_VALUE%>" name="rdoMenuCodeSitei" id="rdoMenuCodeSitei_1" <% =cfCompareToChecked(P_CON_MENU_CODE_VALUE,xMenuCodeKubun)%>>
			    <label for="rdoMenuCodeSitei_1">値指定</label>
			    <input type="radio" value="<% = P_CON_MENU_CODE_MULTI%>" name="rdoMenuCodeSitei" id="rdoMenuCodeSitei_2" <% =cfCompareToChecked(P_CON_MENU_CODE_MULTI,xMenuCodeKubun)%>>
			    <label for="rdoMenuCodeSitei_2">複数指定</label>
			    <input type="radio" value="<% = P_CON_MENU_CODE_MATCH%>" name="rdoMenuCodeSitei" id="rdoMenuCodeSitei_3" <% =cfCompareToChecked(P_CON_MENU_CODE_MATCH,xMenuCodeKubun)%>>
			    <label for="rdoMenuCodeSitei_3">前方一致</label>	
			    <input type="radio" value="<% = P_CON_MENU_CODE_RANGE%>" name="rdoMenuCodeSitei" id="rdoMenuCodeSitei_4" <% =cfCompareToChecked(P_CON_MENU_CODE_RANGE,xMenuCodeKubun)%>>
			    <label for="rdoMenuCodeSitei_4">範囲指定</label>		    
	        </td>
	    </tr>
	    <tr>
	        <td class="cell_header">
	            メニュー名称
	        </td>
	        <td class="cell_field" colspan ="3">
                ＊<input type="text" id="txtMenuName" name="txtMenuName" size ="60" maxlength="50" value="<% = xMenuName%>"/>＊
	        </td>
	    </tr>
	    <%End If %>
	    <%If apintDataType = P_CON_DATA_MODE_FURIKAE Or apintDataType = P_CON_DATA_MODE_HAIKI Or apintDataType = P_CON_DATA_MODE_HANSEIHIN Then %>
	    <tr>
	        <td class="cell_header">
	            食材抽出対象区分
	        </td>
	        <td class="cell_field" colspan="3">
			    <input type="radio" value="<% = P_CON_RECIPE_DEPLOY_BEFORE%>" name="rdoOpenRecipeChk" id="rdoOpenRecipe_Before" <% =cfCompareToChecked(P_CON_RECIPE_DEPLOY_BEFORE,xChushutsuKubun)%>>
			    <label for="rdoOpenRecipe_Before" id="lblOpenRecipeChk_<% = P_CON_RECIPE_DEPLOY_BEFORE%>">レシピ展開前</label>
			    <input type="radio" value="<% = P_CON_RECIPE_DEPLOY_AFTER %>" name="rdoOpenRecipeChk" id="rdoOpenRecipe_After" <% =cfCompareToChecked(P_CON_RECIPE_DEPLOY_AFTER,xChushutsuKubun)%>>
			    <label for="rdoOpenRecipe_After" id="lblOpenRecipeChk_<% = P_CON_RECIPE_DEPLOY_AFTER%>">レシピ展開後</label>
	        </td>
	    </tr>
	    <%End If %>
	    <tr>
	        <td class="cell_header">
	            食材分類【中分類】
	        </td>
	        <td class="cell_field" colspan="3">
			    <select id="idDaiChuBunruiSelector" name="idDaiChuBunruiSelector" class="sel_100per" size="4" multiple="multiple" style="height:60px">
			    </select>
				<input type="hidden" id="idSelect_DaiChuBunrui_InitValue"    value="<% = xSelectDaiBunrui & "," & xSelectChuBunrui%>">
				<input type="hidden" id="idSelect_DaiChuBunrui_FlagNoSelect" value="1">	        
	        </td>

	    </tr>	

	    <tr>
	        <td class="cell_header">
	            食材コード
	        </td>
	        <td class="cell_field" colspan="3">
	            <input type="text" id="txtShokuzaiCodeFrom" name="txtShokuzaiCodeFrom" style="ime-mode: disabled;" size="20" maxlength ="13" value="<%=xShokuzaiCodeFrom %>"/>
	            <textarea id="txtShokuzaiCodeMulti" name="txtShokuzaiCodeMulti" style="ime-mode: disabled;" rows="3" cols="16" ><%=Replace(xShokuzaiCodeMulti,",",vbCrLf) %></textarea>
	            ～
	            <input type="text" id="txtShokuzaiCodeTo" name="txtShokuzaiCodeTo" style="ime-mode: disabled;" size="20" maxlength ="13" value="<%=xShokuzaiCodeTo %>"/> 
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_VALUE%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_1" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_VALUE,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_1">値指定</label>
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_MULTI%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_2" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_MULTI,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_2">複数指定</label>
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_MATCH%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_3" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_MATCH,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_3">前方一致</label>	
			    <input type="radio" value="<% = P_CON_SHOKUZAI_CODE_RANGE%>" name="rdoShokuzaiCodeSitei" id="rdoShokuzaiCodeSitei_4" <% =cfCompareToChecked(P_CON_SHOKUZAI_CODE_RANGE,xShokuzaiCodeKubun)%>>
			    <label for="rdoShokuzaiCodeSitei_4">範囲指定</label>		    
	        </td>	    
	    </tr>
	    <tr>
	        <td class="cell_header">
	            半製品区分
	        </td>
	        <td class="cell_field" colspan="3">
			    <input type="radio" value="<%=P_CON_KBN_ALL %>" name="rdoHanSeihinKubun" id="rdoHanSeihinKubun_All" <% =cfCompareToChecked(0,xHanseihinKubun)%>>
			    <label for="rdoHanSeihinKubun_All" id="lblHanSeihinKbn_<%=P_CON_KBN_ALL %>">全て</label>
			    <input type="radio" value="<%=P_CON_KBN_HANSEIHIN %>" name="rdoHanSeihinKubun" id="rdoHanSeihinKubun_Shokuzai" <% =cfCompareToChecked(1,xHanseihinKubun)%>>
			    <label for="rdoHanSeihinKubun_Shokuzai" id="lblHanSeihinKbn_<%=P_CON_KBN_HANSEIHIN %>">食材のみ</label>
			    <input type="radio" value="<%=P_CON_KBN_SHOKUZAI %>" name="rdoHanSeihinKubun" id="rdoHanSeihinKubun_Hanseihin" <% =cfCompareToChecked(2,xHanseihinKubun)%>>
			    <label for="rdoHanSeihinKubun_Hanseihin" id="lblHanSeihinKbn_<%=P_CON_KBN_SHOKUZAI %>">半製品のみ</label>			
	        </td>
	    </tr>	
	    <tr>
	        <td class="cell_header">
	            食材名
	        </td>
	        <td class="cell_field" colspan ="3">
                ＊<input type="text" id="txtShokuzaiName" name="txtShokuzaiName" size ="60" maxlength="50" value="<% = xShokuzaiName%>"/>＊
	        </td>
	    </tr>		
        <%If apintDataType = P_CON_DATA_MODE_ZAIKO Then %>
            <tr>
	        <td class="cell_header">
	            
	        </td>
	        <td class="cell_field" colspan ="3">
                <label for="chkSelectJissekizero_except" >実績ゼロデータを含む</label>
                <input type="checkbox" name="chkSelectJissekizero_except" id="chkSelectJissekizero_except" value="0" >
                <!-- <input type=checkbox onClick="this.form.chkSelectJissekizero_except.value=((this.checked) ? 0:1)" <% cwStr(cfCompareToChecked(apJissekizeroCookie, 0)) %>>
                <input type=hidden value="apJissekizeroCookie" name="chkSelectJissekizero_except" id="chkSelectJissekizero_except" /> -->
	        </td>
	    </tr>	
        <%End If %>
	
	</table>
	
    <div style="width:800px;">
	    <img src="<% = G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button right" style="margin-top: 10px;"
	     alt="入力リセット" title="入力リセット" />
    </div>





	<%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= Right(Session("PROCID"),1) %>" />
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>" />
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>" />
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>" />
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_FormId"            value="frmConfig" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" aspitignore="true" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<input type="hidden" id="hidDataType" name="hidDataType" value="<% = Request("hidDataType") %>"/>
	<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="<% = Request("hidShoriMode") %>"/>
	<input type="hidden" id="hidMeisaiSearchResult"	value="0" />
	<input type="hidden" id="hidComType" name="hidComType" value="<% = Trim(Session("wk_ComType")) %>"/>
	<input type="hidden" id="hidZaikoKikanFrom" name="hidZaikoKikanFrom" value="<% = afGetZaikoKikan(1, true) %>"/>
	<input type="hidden" id="hidZaikoKikanTo" name="hidZaikoKikanTo" value="<% = afGetZaikoKikan(2, true) %>"/>
	<input type="hidden" id="hidZaikoKikanFrom_0" name="hidZaikoKikanFrom_0" value="<% = afGetZaikoKikan(1, true) %>"/>
	<input type="hidden" id="hidZaikoKikanTo_0" name="hidZaikoKikanTo_0" value="<% = afGetZaikoKikan(2, true) %>"/>
    <%If apintFcMode <> G_CON_FC_MODE_SEE And apintFcMode <> G_CON_FC_MODE_SER And apintFcMode <> G_CON_FC_MODE_SVR Then%>
	<input type="hidden" id="idKigyoSelector" name="selKigyo" value="<%= aplngLogonKigyoCd %>"/>	
	<%Else %>    
		<%
		For xIdx = 0 To apintZaikoControlCnt - 1
		%>
			<input type="hidden" id="hidZaikoKikanFrom_<% cwStr(aparrZaikoControlTbl(1,xIdx)) %>" value="<% cwStr(aparrZaikoControlTbl(5,xIdx)) %>"/>
			<input type="hidden" id="hidZaikoKikanTo_<% cwStr(aparrZaikoControlTbl(1,xIdx)) %>" value="<% cwStr(aparrZaikoControlTbl(6,xIdx)) %>"/>
		<%
		Next
		%>		
    <%End If %>
	<%If apintPatternMode = 0 Then %>
	<%'ダウンロード実行用hidden %>
	<input type="hidden" name="hidDataTypeName" id="hidDataTypeName"/>
	<input type="hidden" name="hidDLPatternName" id="hidDLPatternName"/>
	<input type="hidden" name="txtDefaultDLFileName" id="txtDefaultDLFileName" value="<%=aparrDownloadPatternTbl(2,apintPatternCd_Idx) %>"/>
	<input type="hidden" name="hidOpenRecipeKbnName" id="hidOpenRecipeKbnName"/>
	<input type="hidden" name="hidPressFormatName" id="hidPressFormatName"/>
	<input type="hidden" name="hidDateKbn" id="hidDateKbn"/>
    <input type="hidden" name="hidDLTargetDateFrom" id="hidDLTargetDateFrom"/>
	<input type="hidden" name="hidDLTargetDateTo" id="hidDLTargetDateTo"/>
	<input type="hidden" name="hidDLTargetDate" id="hidDLTargetDate"/>
	<input type="hidden" id="hidPatternCd_Idx" name="hidPatternCd_Idx" value="<% = apintPatternCd_Idx %>"/>
	<input type="hidden" name="hidKigyoSelect" id="hidKigyoSelect"/>
		<%If apintDataType = P_CON_DATA_MODE_FURIKAE Then%>
		<input type="hidden" name="hidMotoChikuSelect" id="hidMotoChikuSelect"/>
		<input type="hidden" name="hidMotoGyotaiSelect" id="hidMotoGyotaiSelect"/>
		<input type="hidden" name="hidMotoTenpoSelect" id="hidMotoTenpoSelect"/>
		<input type="hidden" name="hidMotoBumonSelect" id="hidMotoBumonSelect"/>
		<input type="hidden" name="hidMotoKamokuSelect" id="hidMotoKamokuSelect"/>  
		<input type="hidden" name="hidSakiChikuSelect" id="hidSakiChikuSelect"/>
		<input type="hidden" name="hidSakiGyotaiSelect" id="hidSakiGyotaiSelect"/>
		<input type="hidden" name="hidSakiTenpoSelect" id="hidSakiTenpoSelect"/>
		<input type="hidden" name="hidSakiBumonSelect" id="hidSakiBumonSelect"/>  
		<input type="hidden" name="hidSakiKamokuSelect" id="hidSakiKamokuSelect"/>  
		<input type="hidden" name="hidFurikaeKbn" id="hidFurikaeKbn"/>  
		<%Else %>
		<input type="hidden" name="hidChikuSelect" id="hidChikuSelect"/>
		<input type="hidden" name="hidGyotaiSelect" id="hidGyotaiSelect"/>
		<input type="hidden" name="hidTenpoSelect" id="hidTenpoSelect"/>
		<input type="hidden" name="hidBumonSelect" id="hidBumonSelect"/>
		<%End If %>
		<%If apintDataType = P_CON_DATA_MODE_HAIKI Then%>
		<input type="hidden" name="hidHaikiKbn" id="hidHaikiKbn"/>
		<%End If %>
		<%If apintDataType = P_CON_DATA_MODE_FURIKAE Or apintDataType = P_CON_DATA_MODE_HAIKI Or apintDataType = P_CON_DATA_MODE_URIAGE Then%>
		<input type="hidden" name="hidMenuGroupSelect" id="hidMenuGroupSelect"/>
		<input type="hidden" name="hidMenuBumonSelect" id="hidMenuBumonSelect"/>
		<input type="hidden" name="hidMenuBunrui1Select" id="hidMenuBunrui1Select"/>
		<input type="hidden" name="hidMenuBunrui2Select" id="hidMenuBunrui2Select"/>
		<input type="hidden" name="hidMenuName" id="hidMenuName"/>
		<input type="hidden" name="hidMenuCode" id="hidMenuCode"/>
		<%End If %>
		<%If apintDataType = P_CON_DATA_MODE_FURIKAE Or apintDataType = P_CON_DATA_MODE_HAIKI Or apintDataType = P_CON_DATA_MODE_HANSEIHIN Then %>
		<input type="hidden" name="hidOpenRecipeChk" id="hidOpenRecipeChk"/>
		<%End If %>
		<input type="hidden" name="hidDaiChuBunruiSelect" id="hidDaiChuBunruiSelect"/>
		<input type="hidden" name="hidShokuzaiCode" id="hidShokuzaiCode"/>
		<input type="hidden" name="hidShokuzaiName" id="hidShokuzaiName"/>
		<input type="hidden" name="hidHanSeihinKbn" id="hidHanSeihinKbn"/>
		<%If apintDataType = P_CON_DATA_MODE_ZAIKO Then%>
		<input type="hidden" name="hidJissekiZero" id="hidJissekiZero"/>
		<%End If %>
    <%End If %>
    </div>
</div>

<%

End Sub

%>


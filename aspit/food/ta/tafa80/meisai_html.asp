<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************
	Dim xIdx
%>

<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>

<div id="divKensaku" class="divKensakuFrame" style="height:auto; width:450px">
	<form action="default_vbs.asp" method="POST" name="frmKensaku" onsubmit="return false" target="_self">
	
	<table width="100%">
	<tr><td>

	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="100">
		<col width="340">
	</colgroup>
	
	<tr>
		<td class="common_search_cell_header">
			対象年月
		</td>
		<td class="cell_field" style="padding: 3px;">	
	
		<%If apstrComType <> CON_ASPIT Then
			'管理者以外%>
			<%If Cint(Left(Now,4))=Cint(Left(apstrGatsudo,4)) Then	 '初期表示%>
			
				<select id="idFromYear" name="Taisyo_Year" class="selNum4 Taisyo_YM" >
					<option value='<%=Datepart("yyyy",Dateadd("yyyy",-1,apstrGatsudo))%>'><%=Datepart("yyyy",Dateadd("yyyy",-1,apstrGatsudo))%></option>
					<option value='<%=Cint(Left(apstrGatsudo,4))%>' selected><%=Cint(Left(apstrGatsudo,4))%></option>
				</select>
			
			<%Else	'二回目以降（対象年が変更された場合）%>
				<select id="idFromYear" name="Taisyo_Year" class="selNum4 Taisyo_YM" >
					<option value='<%=Cint(Left(apstrGatsudo,4))%>' selected><%=Cint(Left(apstrGatsudo,4))%></option>
					<option value='<%=Datepart("yyyy",Dateadd("yyyy",1,apstrGatsudo))%>'><%=Datepart("yyyy",Dateadd("yyyy",1,apstrGatsudo))%></option>
				</select>
				
			<%End If%>
			
			
		<%Else
			'管理者ログイン%>
			
			<input type="text" id="idFromYear" name="Taisyo_Year" class="txtNum4" style="vertical-align:middle;" maxlength="4" value="<%=Cint(Left(apstrGatsudo,4))%>"> 
		<% End If%>	
			&nbsp;年&nbsp;
			
			<select id="idFromMonth" name="Taisyo_Month" class="selNum2">
			<%For xIdx = 1 To 12%>
			    <%If xIdx = Cint(Right(apstrGatsudo,2)) Then%>
				    <option value='<% = cfZeroFmt(xIdx,2) %>' selected><%=xIdx%></option>
			    <%Else%>
				    <option value='<% = cfZeroFmt(xIdx,2) %>'><%=xIdx%></option>
			    <%End If%>
		    <%Next%>		
			</select>
			&nbsp;月度&nbsp;
			
		</td>
	</tr> 
	<% If apstrwkComType <> CON_TENPO Then %>
	
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpener" nowrap>
			店舗名
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<input type="hidden" class="Id_SelectBox" value="idTenpoSelector" />

		</td>
		<td class="cell_field" style="padding: 3px;">
			<select id="idTenpoSelector" name="selTenpo" class="sel_MeisaiTenpo">
			</select>
			<input type="hidden" id="idTenpoSelector_InitValue"     value="<% = aplngSelTenpo %>">
			<input type="hidden" id="idTenpoSelector_FlagNoSelect"  value="0">
			<input type="hidden" id="idTenpoSelector_ValueType"     value="<% = G_CON_TENPO_SELECT_VALUE_TYPE_INDEX %>">

		</td>
	</tr>
	<% End If %>
	
	</table>
	
	<table align="right">
	<!-- リセットボタン -->
	<tr>
		<td>
			<img src="<%= G_CON_IMG_BTN_SUB_RESET%>" class="img_button" onclick="afClickReset()" alt="入力リセット" style="margin-top:5px;" align="right">
		</td>
	</tr>
	</table>
	
	</td></tr>
	</table>
	
	<%'共通セレクトボックス・レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcMode %>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngLogonKigyoCd %>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId %>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= apintTenpoKbn %>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDay %>">
	<input type="hidden" id="idSelect_Common_FormId"            value="divKensaku" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
	<input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
	<input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
		
	<input type="hidden" id="idBunseki" value="<%= apintBunseki %>" />	<%'分析金額%>
	
	<%'パラメータクエリ用hidden項目 %>
	<input type="hidden" id="idWeekStartDay" value="<%= apintWStartDay %>" />
	<input type="hidden" id="idWeekStartDate" value="<%= apstrWStartDate %>" />
	<input type="hidden" id="idKessanMonth" value="<%= apintKessanMonth %>" />
	<input type="hidden" id="idKessanDay" value="<%= apintKessanDay %>" />
	<input type="hidden" id="idNendoFlg" value="<%= apintNendoFlg %>" />
	<input type="hidden" id="idGatsudoFlg" value="<%= apintGatsudoFlg %>" />
	
	<%'-- Reset用hidden項目 %>
	<input type="hidden" id="hidDefaultYear"  value="<%=Cint(Left(Now,4))%>">
	<input type="hidden" id="hidDefaultMonth"  value="<%=Cstr((Mid(Now,6,2)))%>">
	<input type="hidden" id="hidDefaultDay"  value="<% =Cint(Right(apstrKitenDay,2))%>">
	<input type="hidden" id="hidResetTenpoIdx" value="<%=0%>">

	<%'--検索条件ラベル用hidden項目 %>
	<input type="hidden" id="hidTaisyoTenpo">
	
	</form>
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>


<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>

<div id="divMeisai" style="height:auto;">
</div>


<%
'--------------------------------------------------
' レイヤー
'--------------------------------------------------
%>

<%
'店舗検索レイヤー用
Call csCreateTenpoSearchLayerHtml_Param(False)

End Sub
%>



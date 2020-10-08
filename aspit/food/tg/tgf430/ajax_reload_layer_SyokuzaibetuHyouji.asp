<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/default_html.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_vbs.asp"-->
<%

call SyokuzaibetuHyouji()
'************************************************************************
'*  ÉtÉ@ÉCÉãñº	: ajax_reload_layer_SyokuzaibetuHyouji.asp
'*  ã@î\äTóv	: êHçﬁï\é¶ÉåÉCÉÑÅ[ÇÃçƒì«çûÇ›
'*  îıçl		:
'*  çXêVóöó	: Rev 13.11.19 êVãKçÏê¨ by ê¨îˆ
'*              : Rev 15.1.14  ÉfÅ[É^èCê≥ïsâ¬éûêHçﬁï\é¶ã@î\í«â¡(ïsãÔçáëŒâû) by tamura
'*              : Rev 15.9.3  No.15_050 ÉGÉâÅ[åüímÅAëÄçÏÉçÉOéÊìæ êVãKä÷êîì±ì¸ by ññâi
'*              : Rev 20.10.1  No.191 help-5956 êUë÷ì`ï[ÇÃÉ}ÉCÉiÉXêîó ÅEíPâøì¸óÕÇïsâ¬Ç∆Ç∑ÇÈëŒâû by êºñÏ
'************************************************************************
function SyokuzaibetuHyouji()
	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xintResult
    Dim xResultCode
    	
	Dim xlngLogonKigyoCd        'ÉçÉOÉCÉìäÈã∆CD
	
	' ÉpÉâÉÅÅ[É^
	Dim xstrMenuCd       '-- “∆≠∞∫∞ƒﬁ
	Dim xintGyouBangou   '-- çsî‘çÜ
	Dim xintReadOnlyFlag '-- ì«Ç›éÊÇËêÍópÃ◊∏ﬁ
	
	'èoóÕÉtÉHÅ[É}ÉbÉgèÓïÒï€éùîzóÒ
	' óÒ0  : SESSIONID
	' óÒ1  : çÏê¨ì˙éû
    ' óÒ2  : äÈã∆CD
    ' óÒ3  : çsî‘çÜ
	' óÒ4  : é}î‘çÜ
    ' óÒ5  : “∆≠∞CD
    ' óÒ6  : äÈã∆êHçﬁCD
	' óÒ7  : äÈã∆êHçﬁñºèÃ
    ' óÒ8  : êUë÷êîó 
    ' óÒ9  : íPà ñºèÃ
    ' óÒ10 : íPâø
	' óÒ11 : ã‡äz
    ' óÒ12 : ìEóv
	Dim xMenuShokuzaiTbl()
	Dim xMenuShokuzaiCnt
	
	Dim xintHoukou
    Dim xintMaxRec
    Dim xintRecNo
    
    'âÊñ ï\é¶óp
    Dim xFurikaeKingaku
    Dim xFurikaeSuryo
    
	'--------------------------------------------------------
	' ÉZÉbÉVÉáÉìÉ`ÉFÉbÉN
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

	'--------------------------------------------------------
	' DBê⁄ë±
	'--------------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
    xintHoukou = 0
    xintMaxRec = 99
    xintRecNo = 0

    Set objBASP = Server.CreateObject("BASP21")
    Set xParameterList = New ParameterList
    apstrLogName = SESSION("PROCID")
	
	'POSTÇ≥ÇÍÇΩílÇéÊìæ
	xlngLogonKigyoCd        = cfTryCLng(Trim(Session("wk_ComCd")), 0)                '-- ÉçÉOÉIÉìäÈã∆CD
	apstrStartUpDateTime    = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP) '-- ÉAÉvÉäÉPÅ[ÉVÉáÉìãNìÆì˙éû
    xstrMenuCd              = Trim(CStr(Request("strMenuCd")))                       '-- “∆≠-CD
    xintReadOnlyFlag        = cfTryCLng(Trim(Request("intReadOnlyFlag")), 0)         '-- ì«Ç›éÊÇËêÍópÃ◊∏ﬁ(0:ï“èWâ¬ÅA1:ì«Ç›éÊÇËêÍóp)
    
    xFurikaeSuryo           = cfRequestToCStr("xFurikaeSuryo")
    If Trim(xFurikaeSuryo) <> "" then
        xFurikaeSuryo = CSng(xFurikaeSuryo)
    else
        xFurikaeSuryo = 0
	end if	
	
	'--------------------------------------------------------
	' ÉèÅ[ÉNÉeÅ[ÉuÉãÇ©ÇÁï\é¶ëŒè€“∆≠∞Çç\ê¨Ç∑ÇÈêHçﬁèÓïÒÇéÊìæ
	'--------------------------------------------------------
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[SESSIONID]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[çÏê¨ì˙éû]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[äÈã∆CD]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[çsî‘çÜ]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[é}î‘çÜ]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[“∆≠∞CD]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[äÈã∆êHçﬁCD]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[äÈã∆êHçﬁñºèÃ]"
    xSql = xSql & ",ROUND([WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[êHçﬁóòópó ] * [WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[í≤óùî{ó¶] * " & xFurikaeSuryo & ", 3)"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[íPà ñºèÃ]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[íPâø]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[íPâø] * [WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[êHçﬁóòópó ] * " & xFurikaeSuryo
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[ìEóv]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[í≤óùî{ó¶]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[êHçﬁóòópó ]"
    xSql = xSql & ",[WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[êHçﬁóòópó ] * " & xFurikaeSuryo 'íPâøíPà Ç≈ÇÃêîó 
    
	xSql = xSql & " FROM [WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ]"
	xSql = xSql & " WHERE [WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[SESSIONID] = '" & Session.SessionID & "'" 
	xSql = xSql & " AND [WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[çÏê¨ì˙éû] = '" & apstrStartUpDateTime & "'"
	xSql = xSql & " AND [WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[äÈã∆CD] = " & xlngLogonKigyoCd
	xSql = xSql & " AND [WTS_êUë÷ì`ï[MF_“∆≠∞êHçﬁ].[“∆≠∞CD] = '" & xstrMenuCd & "'"

	'SQLé¿çs

    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,xintHoukou, xintMaxRec,xintRecNo, xMenuShokuzaiCnt, xMenuShokuzaiTbl,"SyokuzaibetuHyouji(ajax_reload_layer_SyokuzaibetuHyouji.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		xintResult = P_CON_MEISAI_KENSAKU_SUCCESS
	Case SQL_DATA_NONE
		xintResult = P_CON_MEISAI_KENSAKU_NONE
    Case Else
        xintResult = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
    End Select

	
	'--------------------------------------------------------
	' DBê⁄ë±âèú
	'--------------------------------------------------------
	Call cfCloseDatabase
	
    '--------------------------------------------------------
	' ï‘ãpÉfÅ[É^çÏê¨
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Select Case xintResult
	Case P_CON_MEISAI_KENSAKU_ERROR		        'ÉGÉâÅ[î≠ê∂
		Response.Write("err")
		Response.End
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE	'É^ÉCÉÄÉAÉEÉg
		Response.Write("timeout")
		Response.End
	Case P_CON_MEISAI_KENSAKU_NONE	    	    'åüçıåãâ ñ≥Çµ
		Response.Write("data_none")
		Response.End
	Case P_CON_MEISAI_KENSAKU_SUCCESS	'åüçıê¨å˜
	End Select

%>

<table width="100%" class="tbl_radius tbl_shadow tbl_border" id="idMenuShokuzaiTable">
      <tr>
          <th class="cell_header cell_center" width="10%" nowrap>êHçﬁÉRÅ[Éh</th>
          <th class="cell_header cell_center" width="30%" nowrap>êHçﬁñº</th>
          <th class="cell_header cell_center" width="7%"  nowrap>êUë÷êîó </th>
          <th class="cell_header cell_center" width="7%"  nowrap>í≤óùíPà </th>
          <th class="cell_header cell_center" width="10%" nowrap>íPâø(í≤óùíPà )</th>
          <th class="cell_header cell_center" width="10%" nowrap>íPâø</th>
          <th class="cell_header cell_center" width="10%" nowrap>ã‡äz</th>
          <th class="cell_header cell_center" width="16%" nowrap>ìEóv</th>
      </tr>
      
      <%For xIdx = 0 To UBound(xMenuShokuzaiTbl,2)%>
      
        <tr class="meisai">
            <%' ÅyäÓñ{èÓïÒÅiîÒï\é¶ÅjÅz ------------------------------------------------------------------------------------------------------ %>
            <%' ÅySESSIONIDÅz %>
            <input type="hidden" id="idShokuzaibetsu_SESSIONID_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(0, xIdx) %>" />
            <%' ÅyçÏê¨ì˙éûÅz %>
            <input type="hidden" id="idShokuzaibetsu_StartUpDateTime_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(1, xIdx) %>" />
            <%' ÅyäÈã∆CDÅz %>
            <input type="hidden" id="idShokuzaibetsu_KigyouCd_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(2, xIdx) %>" />
            <%' Åyçsî‘çÜÅz %>
            <input type="hidden" id="idShokuzaibetsu_GyouBangou_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(3, xIdx) %>" />
            <%' Åyé}î‘çÜÅz %>
            <input type="hidden" id="idShokuzaibetsu_EdaBangou_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(4, xIdx) %>" />
            <%' Åy“∆≠∞∫∞ƒﬁÅz %>
            <input type="hidden" id="idShokuzaibetsu_MenuCd_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(5, xIdx) %>" />
            <%' Åyí≤óùî{ó¶Åz %>
            <input type="hidden" id="idShokuzaibetsu_Bairitu_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(13, xIdx) %>" />
            <%' ÅyêHçﬁóòópó Åz %>
            <input type="hidden" id="idShokuzaibetsu_RecipeSu_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(14, xIdx) %>" />
            <%' ÅyêUë÷êîó Åz %>
            <input type="hidden" id="idInputShokuzaibetsu_FurikaeSuryo_<% = xIdx %>" name="<%= xIdx %>" value="<% = xMenuShokuzaiTbl(15, xIdx) %>" />

            <%' ÅyâÊñ ï\é¶èÓïÒÅz------------------------------------------------------------------------------------------------------------- %>
            <%' ÅyêHçﬁ∫∞ƒﬁÅz %>
            <td class="cell_field" id="idShokuzaibetsu_ShokuzaiCd_<%= xIdx %>" name="<%= xIdx %>"><% = xMenuShokuzaiTbl(6, xIdx) %></td>
            <%' ÅyêHçﬁñºèÃÅz %>
            <td class="cell_field" id="idShokuzaibetsu_ShokuzaiNm_<%= xIdx %>" name="<%= xIdx %>"><% = xMenuShokuzaiTbl(7, xIdx) %></td>
            <%' ÅyêUë÷êîó Åz %>
            <td class="cell_field cell_right" id="idShokuzaibetsu_FurikaeSuryo_<% = xIdx %>" name="<%= xIdx %>"><% = formatNumber(xMenuShokuzaiTbl(8, xIdx),3) %></td>
            <%' ÅyíPà Åz %>
            <td class="cell_field cell_center" id="idShokuzaibetsu_TaniNm_<% = xIdx %>" name="<%= xIdx %>"><% = xMenuShokuzaiTbl(9, xIdx) %></td>
            <%' ÅyíPâø(í≤óùíPà )Åz %>
            <td class="cell_field cell_right" id="idShokuzaibetsu_ChoriTanka_<% = xIdx %>" name="<%= xIdx %>"><% = formatNumber(ccur(xMenuShokuzaiTbl(10, xIdx))/ccur(xMenuShokuzaiTbl(13, xIdx)),2) %></td>
            <%' ÅyíPâøÅz %>
	<%if Cstr(Session("Wk_ComType"))="3" and xintReadOnlyFlag <> 1 then %> 
			<td class="cell_field" id="idShokuzaibetsu_Tanka_<% = xIdx %>" name="<%= xIdx %>"><input class="" type="text" name="<% = xIdx %>" id="idInputShokuzaibetsu_Tanka_<% = xIdx %>" value="<% = xMenuShokuzaiTbl(10, xIdx) %>" maxlength="10" size="11" style="ime-mode:disabled;width:100%;text-align:right" onchange="asSyokuzaiHyoujiCheckInput(2,'idInputShokuzaibetsu_Tanka_',<% = xIdx %>);"></td>
 	<%else %> 
           <td class="cell_field cell_right" id="idShokuzaibetsu_Tanka_<% = xIdx %>" name="<%= xIdx %>"><input class="" type="hidden" name="<% = xIdx %>" id="idInputShokuzaibetsu_Tanka_<% = xIdx %>" value="<% = xMenuShokuzaiTbl(10, xIdx) %>" ><% = formatNumber(xMenuShokuzaiTbl(10, xIdx),2,-1,0,-1) %></td>
	<%end if %> 
           <%' Åyã‡äzÅz %>
            <td class="cell_field cell_right" id="idShokuzaibetsu_Kingaku_<% = xIdx %>" name="<%= xIdx %>">
            <%
			                        xFurikaeKingaku = CLng(xMenuShokuzaiTbl(11, xIdx))
			                        If xFurikaeKingaku = 0 Then
						                xFurikaeKingaku = "0"
					                Else
					                    If (xFurikaeKingaku - Fix(xFurikaeKingaku)) = 0 Then
						                    xFurikaeKingaku = cfFormatCommaNumber((Fix(CCur(xFurikaeKingaku))),0)
					                    Else
						                    xFurikaeKingaku = cfFormatCommaNumber((Fix(CCur(xFurikaeKingaku))),0) & "." & Mid((xFurikaeKingaku - Fix(xFurikaeKingaku)), 3)
						                End If
					                End If
			                      %><%= xFurikaeKingaku %>
            </td>
            <%' ÅyìEóvÅz %>
			<%if xintReadOnlyFlag = 1 then%>
				<td class="cell_field cell_left" id="idShokuzaibetsu_Tekiyou_<% = xIdx %>" name="<%= xIdx %>"><% = xMenuShokuzaiTbl(12, xIdx) %></td>
			<%else%>
            	<td class="cell_field" id="idShokuzaibetsu_Tekiyou_<% = xIdx %>" name="<%= xIdx %>"><input type="text" class="" name="<% = xIdx %>" id="idInputSyokuzaibetsuTekiyou_<% = xIdx %>" value="<% = xMenuShokuzaiTbl(12, xIdx) %>" maxlength="25" size="26" style="width:100%;" onchange="asSyokuzaiHyoujiCheckInput(1,'idInputSyokuzaibetsuTekiyou_',<% = xIdx %>);"></td>
            <%end if%>
        </tr>
        <% Next %>
</table>
<input type="hidden" id="idExistFubi" value="0" />
<br />
<table width="100%">
    <tr>
		<td class="cell_right">
			<img src="<%= G_CON_IMG_BTN_SUB_TEMPSAVE%>" id="imgMenuSyokuzaiChange" name="imgMenuSyokuzaiChange" alt="àÍéûï€ë∂" class="img_right img_button " <%if xintReadOnlyFlag = 1 then%>style="display:none;"<%end if%>>
		</td>
	</tr>
</table>

<%
end function
 %>
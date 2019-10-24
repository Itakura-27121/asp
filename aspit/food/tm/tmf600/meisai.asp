<!-- meisai -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: meisai.asp
'*	版数			: 001
'*	機能概要		: 部署マスタ画面表示
'*	備考			:
'*	更新履歴		: 2012/03/29 Rev 12.3.29  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
Dim xBusyoInfoTbl        	   '部署情報
Dim xTyoseiJikan         	   '調整時間
Dim xIdxStr
Dim xIdxDB
Dim xIdxH
Dim xIdxM
Dim xMinute
   
   '部署上位CDのコンボボックス設定
   	xBusyoInfoTbl = Array(apDataTbl(P_CON_COL_BUSYOJYOICD,0), _
                          apDataTbl(P_CON_COL_BUSYOCD,0), _
                          apDataTbl(P_CON_COL_BUSYONAME,0), _
                          apDataTbl(P_CON_COL_SEISANSEI,0), _
                          apDataTbl(P_CON_COL_SEKYAKUSU,0), _
                          apDataTbl(P_CON_COL_TIME,0), _
                          apDataTbl(P_CON_COL_HOKO,0))
    
    '調整時間の編集
    If (agstrPhase <> P_CON_PHASE_NEW) Or (agstrBkPhase = P_CON_PHASE_COPY) Then
        If agstrPhase = P_CON_PHASE_SELECT Then
            xTyoseiJikan = Split(CStr(apDataTbl(P_CON_COL_TIME, 0)),".")
        Else
            xTyoseiJikan = Split(CStr(apDataTbl(P_CON_COL_TIME, 0)),",")
        End IF
    End If
    
%>

<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
    <div id="divButtonBlock" style="width: 550px; margin-top:10px;">
		<span style="color: red; font-weight: bold; float: left;"><% = agstrMessage %></span>
		<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgReset" alt="入力リセット" class="img_right img_button" />
	</div>
	<table id="tblMain" width="550px" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
	<tr>
		<td width="140px" class="cell_header cell_center" nowrap>部署上位コード</td>
		<td width="220px" class="cell_field" nowrap>
			<select id="selBusyoJyoiCd" name="selBusyoJyoiCd" class="sel_90per">
				<%  '調整時間の"時間"のコンボボックスを作成、データと一致するもの選択する
				If agBusyoJyoiFlg = true Then
				    If (agstrPhase <> P_CON_PHASE_NEW) Or (agstrBkPhase = P_CON_PHASE_COPY) Then
				        For xIdxStr = 0 To Ubound(apBusyoJyoiSqlTbl)
				            If xIdxStr = CLng(apDataTbl(P_CON_COL_BUSYOJYOICD, 0)) Then
				%>
				                <option value="<%= xIdxStr %>" selected><%= apBusyoJyoiSqlTbl(1, xIdxStr) %></option>
				<%
				            Else
				%>
				                <option value="<%= xIdxStr %>"><%= apBusyoJyoiSqlTbl(1, xIdxStr) %></option>
				<%
				            End IF
				        Next
				    Else
				        Call csMakeList(apBusyoJyoiSqlTbl, 0, 1, apBusyoJyoiSqlTbl(0, 0), False, 2)
				    End IF
				Else
				    If (agstrPhase <> P_CON_PHASE_NEW) Or (agstrBkPhase = P_CON_PHASE_COPY) Then
				        For xIdxDB = 0 To Ubound(apBusyoJyoiIniTbl)
				            If xIdxDB = CLng(apDataTbl(P_CON_COL_BUSYOJYOICD, 0)) Then
				%>
				                <option value="<%= xIdxDB %>" selected><%= apBusyoJyoiIniTbl(1, xIdxDB) %></option>
				<%
				            Else
				%>
				                <option value="<%= xIdxDB %>"><%= apBusyoJyoiIniTbl(1, xIdxDB) %></option>
				<%
				            End IF
				        Next
				    Else
				        Call csMakeList(apBusyoJyoiIniTbl, 0, 1, apDataTbl(P_CON_COL_BUSYOJYOICD, 0), False, 2)
				    End IF
                End if
				%>
			</select>
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>部署コード</td>
		<td class="cell_field clearfix" nowrap>
		    <%	If agstrPhase = P_CON_PHASE_SELECT Then %>
		    <label name="lblBusyoCd" id="lblBusyoCd"><% = apDataTbl(P_CON_COL_BUSYOCD, 0) %></label></td>
			<%	Else %>
			<input type="text" id="selBusyoCd" name="selBusyoCd" class="txtNum8 left" maxlength="4" value="<% = apDataTbl(P_CON_COL_BUSYOCD, 0) %>"
			 onblur="frmMain.hidBusyoCd.value = this.value;$('#lblBusyoCd').html(this.value);$('#lblBusyoCd_Ouen').html(this.value);" />
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="img_button right" />
			<%	End If %>
			<input type="hidden" id="hidBusyoCd" name="hidBusyoCd" value="<% = apDataTbl(P_CON_COL_BUSYOCD, 0) %>">
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>部署名称</td>
		<td class="cell_field clearfix" nowrap>
			<input type="text" id="selBusyoNm" name="selBusyoNm" class="left" style="width: 320px" maxlength="30"
			 value="<% = apDataTbl(P_CON_COL_BUSYONAME, 0) %>">
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="img_button right" />
		</td>
	</tr>
	
	<tr>
		<td class="cell_header cell_center" nowrap>標準生産性</td>
		<td class="cell_field clearfix" nowrap>
			<input type="text" id="selSeisansei" name="selSeisansei" class="txtNum6 left" maxlength="4" value="<% = apDataTbl(P_CON_COL_SEISANSEI, 0) %>">
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>標準接客数</td>
		<td class="cell_field clearfix" nowrap>
			<input type="text" id="selSekyakusu" name="selSekyakusu" class="txtNum8 left" maxlength="6" value="<% = apDataTbl(P_CON_COL_SEKYAKUSU, 0) %>">
			<img src="<% = G_CON_IMG_ICON_REQUIRED %>" class="right" />
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>調整時間</td>
		<td class="cell_field" colspan="3" nowrap>
			<select name="selTyoseiJikan" id="selTyosei_Hour" class="selNum2">
			<%  '調整時間の"時間"のコンボボックスを作成、データと一致するもの選択する
			    If (agstrPhase <> P_CON_PHASE_NEW) Or (agstrBkPhase = P_CON_PHASE_COPY) Then
			        For xIdxH = 0 To 3
				        If xIdxH = CLng(xTyoseiJikan(0)) Then
			%>
                            <option value="<%= xIdxH %>" selected><%= xIdxH %></option>
            <%
                        Else
            %>
                            <option value="<%= xIdxH %>"><%= xIdxH %></option>
            <%
                        End If
                    Next
                Else
                    Call csMakeNumberListStep(0, 3, 1, 1, "0", Null, True)
                End IF
            %>
			</select> 時間
			
			<select name="selTyoseiJikan" id="selTyosei_Minute" class="selNum2">
			<%  '調整時間の"分"のコンボボックスを作成、データと一致するもの選択する
			    If (agstrPhase <> P_CON_PHASE_NEW) Or (agstrBkPhase = P_CON_PHASE_COPY) Then
			        For xIdxM = 0 To 45  Step 15
				        If xIdxM = CLng(xTyoseiJikan(1)) Then
				            If xIdxM = 0 Then
				                xMinute = "00"
				            Else
				                xMinute = xIdxM
				            End If
			%>
                            <option value="<%= xIdxM %>" selected><%= xMinute %></option>
            <%
                        Else
                            If xIdxM = 0 Then
				                xMinute = "00"
				            Else
				                xMinute = xIdxM
				            End If
            %>
                            <option value="<%= xIdxM %>"><%= xMinute %></option>
            <%
                        End If
                    Next
                Else
                    Call csMakeNumberListStep(0, 45, 15, 2, "00", Null, True)
                End IF
            %>
			</select> 分
		</td>
	</tr>
	<tr>
		<td class="cell_header cell_center" nowrap>調整方向</td>
		<td class="cell_field" colspan="3" nowrap>
			<input type="radio" id="selTyosei_Hoko0" name="selTyosei_Hoko"
			 value="0" <% = cfCompareToChecked(CLng(apDataTbl(P_CON_COL_HOKO, 0)), 0) %> />
			<label for="selKyuyo_2">前</label>
			
			<input type="radio" id="selTyosei_Hoko1" name="selTyosei_Hoko"
			 value="1" <% = cfCompareToChecked(CLng(apDataTbl(P_CON_COL_HOKO, 0)), 1) %> />
			<label for="selKyuyo_1">後</label>
		</td>
	</tr>
	</table>
	
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" />
	
<%  '検索条件保持用hidden %>
	<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=apstrSearchDispMaxCnt%>" />
	<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=apstrSearchSelKigyoCd%>" />
	<input type="hidden" name="hidSearchBusyoCd"  value="<% = Request("lblBusyoCd") %>" />
	<input type="hidden" name="hidSearchBusyoCdFrom" value="<%=apstrSearchBusyoCdFrom%>" />
	<input type="hidden" name="hidSearchBusyoCdTo"   value="<%=apstrSearchBusyoCdTo%>" />
	<input type="hidden" name="hidSearchCdType"      value="<%=apstrSearchCdType%>" />
	<input type="hidden" name="hidSearchBusyoNm"	 value="<%=apstrSearchBusyoNm%>" />
	<input type="hidden" name="hidSearchNmType"      value="<%=apstrSearchNmType%>" />
	<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou" value="<%=apstrSearchHoukou%>" />
	<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo" value="<%=apstrSearchRecNo%>" />
	<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg" value="<%=apstrSearchExecFlg%>" />
	<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />
</form>

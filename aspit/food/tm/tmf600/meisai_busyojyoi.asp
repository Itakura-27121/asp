<!-- meisai_busyojyoi -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: meisai_busyojyoi.asp
'*	版数			: 001
'*	機能概要		: 部署マスタ部署上位画面表示
'*	備考			:
'*	更新履歴		: 2012/04/09 Rev 12.4.9  新規作成 by 小川
'*                  : Rev 15.8.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
'セレクトボックスの初期値設定用変数
Dim xBusyJyoiNm             '部署上位名称
Dim xIdx

    xIdx = 0
    
%>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<table id="tblMain" width="500px" class="tbl_radius tbl_shadow tbl_border tbl_Tab"> 
   	<tr>
		<td width="110px" class="cell_header cell_center" colspan="1">部署上位コード</td>
		<td width="230px" class="cell_header cell_center" colspan="1">既定名称</td>
		<td width="200px" class="cell_header cell_center" colspan="1">変更後名称</td>
	</tr>
<%
    Do Until xIdx > 1
	    If agBusyoJyoiFlg = true Then
            xBusyJyoiNm = CStr(apBusyoJyoiSqlTbl(1, xIdx))
        Else
            xBusyJyoiNm = CStr(apBusyoJyoiIniTbl(1, xIdx))
        End IF
%>
	<tr>
		<td class="cell_field cell_right" nowrap label name="lblBusyoJyoiCd" id="lblBusyoJyoiCd"><% = xIdx %></label></td>
		<td class="cell_field" nowrap label name="lblKiteiName" id="lblKiteiName"><% = xBusyJyoiNm %></label></td>
		<td class="cell_field" nowrap>
			<input type="text" id="selChgNm<% = xIdx %>" name="selChgNm<% = xIdx %>" class="center" style="width: 280px" maxlength="20"
			 class="img_button right"/>
		</td>
	</tr>
<%
	xIdx = xIdx+ 1
	Loop
%>
	</table>
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" />
<%  '検索条件保持用hidden %>
    <input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou" value="<%=apstrSearchHoukou%>" />
	<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo" value="<%=apstrSearchRecNo%>" />
	<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg" value="<%=apstrSearchExecFlg%>" />
	<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>" />
</form>

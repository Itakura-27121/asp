<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　		: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrSysDate				'ｼｽﾃﾑ日付

dim apintYearF
dim apintMonthF
dim apintDateF

dim apintYearT
dim apintMonthT
dim apintDateT

Dim apstrCampaignData() 
Dim apintCampaignCnt

%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　	: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
	
	apstrSysDate = Left(cfSetDatetime(), 10)

	
	
	'HTML作成
	call asKensakuMakeHTML

End Sub
%>


<%
Function afGetCampaignNm()
'************************************************************************
'*  関数名　　: Function afGetcampaignNm() 
'*  版数　　　: 001
'*  機能概要　: キャンペーン名を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim xSql		'SQL文

	afGetcampaignNm = False

	xSql = "SELECT M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD,M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝ名 "
	xSql = xSql & "FROM M_ｷｬﾝﾍﾟｰﾝ設定 "
	
	if (apintKbn = CON_TENPO) then
		xSql = xSql & "INNER JOIN ( "
		xSql = xSql & " SELECT 企業CD,ｷｬﾝﾍﾟｰﾝCD "
		xSql = xSql & " FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
		xSql = xSql & " AND   店舗CD = " & aplngTenpoCd 
		xSql = xSql & " GROUP BY 企業CD,ｷｬﾝﾍﾟｰﾝCD "
		xSql = xSql & " ) 商品設定TBL "
		
		xSql = xSql & "ON  M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = 商品設定TBL.企業CD "
		xSql = xSql & "AND M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = 商品設定TBL.ｷｬﾝﾍﾟｰﾝCD "
	
	end if
	
	
	xSql = xSql & "WHERE M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & aplngKigyoCd 
	xSql = xSql & " Order by M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD "
 
	Select Case cfMkArraySearchData(xSql,apintCampaignCnt,apstrCampaignData,false)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetCampaignNm(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		exit function
	Case SQL_DATA_NONE
	Case SQL_SUCCESS
	End Select

	afGetcampaignNm = True

End Function
%>

<%
Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: Rev12.5.25 新規作成 by 佐藤
'************************************************************************
Dim aplngIdx

	'開始日
	apintYearF = cint(left(apstrSysDate,4))
	apintMonthF = cint(mid(apstrSysDate,6,2))
	apintDateF = cint(right(apstrSysDate,2))
		
	'終了日
	apintYearT = cint(left(apstrSysDate,4))
	apintMonthT = cint(mid(apstrSysDate,6,2))
	apintDateT = cint(right(apstrSysDate,2))
		

%>

<!--HTML本文開始-->

<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
	<table width="700px" align="left" class="tbl_radius tbl_border">
	<colgroup>
		<col width="170px" />
		<col />
	</colgroup>  
  
	<!-- 表示件数 -->
	<tr>
		<td class="common_search_cell_header">表示件数</td>
		<td nowrap height="20px" class="cell_field">
			<select size="1" id="selSearch_DispMaxCnt" name="selSearch_DispMaxCnt" class="selNum2">
				<option value="5">5</option>
				<option value="10">10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件		
		</td>
	</tr>	
	
	<!-- キャンペーン名 -->
	<tr>
		<td class="common_search_cell_header">キャンペーン名</td>
		<td nowrap height="20px" class="cell_field">
			
			<select size="1" id="idCampaignNm" name="selCampaignNm" class="sel_100per">
			
				<option value="0" selected>選択なし</option>
				
				<%for aplngIdx = 0 to apintCampaignCnt -1 %>
					<option value="<%=apstrCampaignData(0,aplngIdx)%>"><%=apstrCampaignData(1,aplngIdx)%></option>
				<%next%>
			</select>			
			
		</td>

	</tr>
	
	<!-- 期間指定 -->
	<tr>
		<td class="common_search_cell_header" rowspan=2>キャンペーン期間</td>

		<td class="cell_field cell_select_field">
			<!-- 期間選択ラジオボタン(1:単日指定 2:範囲指定) -->
			<span id="idDateKikanArea">
				<input type="radio" value="1" name="rdoDateKikan" id="rdoDateKikan_1" checked><label id="lblDateKikan_1" for="rdoDateKikan_1">単日指定</label>
				<input type="radio" value="2" name="rdoDateKikan" id="rdoDateKikan_2"><label id="lblDateKikan_2" for="rdoDateKikan_2">範囲指定</label>
			</span>
		</td>			

	</tr>
	<tr>
		<td class="cell_field cell_select_field">
			<!-- ■FROM■ -->
			<span id="idTargetKikanArea_From">
				<!-- 年 -->
				<input type="text" id="idFromYear_k" name="selFromYear" class="txtNum4" value='<%=apintYearF%>' maxlength="4" onchange="afGetYoubi_Fk();">年
				<!--月-->
				<select size="1" id="idFromMonth_k" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_Fk();">
				<%
				for aplngIdx = 1 to 12
					if aplngIdx = apintMonthF then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				月
				<!--日-->
				<select size="1" id="idFromDay_k" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_Fk();">
				<%
				for aplngIdx = 1 to 31
					if aplngIdx = apintDateF then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				日
				<!-- カレンダー -->	
				<!--曜日-->
				<font id="idFromYoubi_k"></font>&nbsp;
				<!-- カレンダー -->
				<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					onclick="csSetCalender('idFromYear_k', 'idFromMonth_k', 'idFromDay_k', 'キャンペーン期間From', '', afGetYoubi_Fk, '1900', '2999', 200, 100);">
				<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			
			<!-- ■TO■ -->
			<span id="idTargetKikanArea_To" style="display:none;">
			～
				<!-- 年 -->
				<input type="text" id="idToYear_k" name="selToYear" class="txtNum4" value='<%=apintYearT%>' maxlength="4" onchange="afGetYoubi_Tk();">年
				<!--月-->
				<select size="1" id="idToMonth_k" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_Tk();">
				<%
		
				for aplngIdx = 1 to  12
					if aplngIdx = apintMonthT then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				月
				<!--日-->
				<select size="1" id="idToDay_k" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_Tk();">
				<%
				for aplngIdx = 1 to 31
					if aplngIdx = apintDateT then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				日
				<!--曜日-->
				<font id="idToYoubi_k"></font>&nbsp;
				<!-- カレンダー -->
				<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					onclick="csSetCalender('idToYear_k', 'idToMonth_k', 'idToDay_k', 'キャンペーン期間To', '', afGetYoubi_Tk, '1900', '2999', 200, 100);">
				<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			
		</td>
	</tr>
	<% if (apintKbn <> CON_TENPO) then '店舗ﾛｸﾞｲﾝ時以外表示 %>
	<!-- キャンペーン登録店舗名 -->

	<tr>
		<td class="cell_header_search cell_select_header TenpoSearchAreaOpener" style="height:100px;">
			キャンペーン登録店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="5" multiple>
			</select>
			<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
			<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
			<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">

		</td>
	</tr>
	<% else %>
	<!-- メニュー検索画面用のダミー -->
		<tr style="display:none">
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener">
				キャンペーン登録店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_select_field">
				<select id="idTenpoSelector_dummy" name="selTenpo" class="sel_100per">
					<OPTION id=idTenpoSelectoeOption_0 value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>"></OPTION>
				</select>
			</td>
		</tr>
	
	<% end if %>
	
	</table>
</td></tr>
<tr><td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="frmKensaku.reset();asjCookieLoad();frmKensaku.rdoDateKikan[0].click();afGetYoubi_Fk();afGetYoubi_Tk();" />
			</td>
		</tr>
	</table>	
</td></tr>
</table>


	<input type="hidden" name="hidTenpoKbn" value="<%=apintKbn%>">
		
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="0">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="0">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrSysDate%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">

</form>

<%
End Sub
%>




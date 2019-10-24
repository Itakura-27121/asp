<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　		: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrSysDate				'ｼｽﾃﾑ日付

Dim apintKbn					'店舗区分(0:店舗 1:本部 2:配送部門)
Dim apstrGetudo					'月度

Dim apstrKitenbi		'基点日

Dim apstrShitei					'対象期間(単日/範囲)

dim apintYearF
dim apintMonthF
dim apintDateF

dim apintYearT
dim apintMonthT
dim apintDateT

Dim apStrCampaignNm
Dim apstrCampaignData() 

%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　	: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
	
	'HTML作成
	call asKensakuMakeHTML

End Sub
%>

<%
Function afGetCampaignNm()
'************************************************************************
'*  関数名　　: Function afGetcampaignNm() 
'*  版数　　　: 001
'*  機能概要　: 最新のキャンペーン名を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
	Dim xSql		'SQL文
Dim xCnt

	afGetcampaignNm = False

	xSql = "SELECT top 1 ｷｬﾝﾍﾟｰﾝCD,ｷｬﾝﾍﾟｰﾝ名,開始日,終了日 "
	xSql = xSql & "FROM M_ｷｬﾝﾍﾟｰﾝ設定 "
	xSql = xSql & "WHERE exists( "
	xSql = xSql & "SELECT M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD "
	xSql = xSql & "FROM M_ｷｬﾝﾍﾟｰﾝ設定詳細 "
	xSql = xSql & "WHERE M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.企業CD "
	xSql = xSql & "And	 M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD = M_ｷｬﾝﾍﾟｰﾝ設定詳細.ｷｬﾝﾍﾟｰﾝCD "
	xSql = xSql & "And	 M_ｷｬﾝﾍﾟｰﾝ設定.企業CD = " & aplngKigyoCd 
	
	if (apintKbn <>"1") then
	'店舗起動の場合は店舗条件を付ける
		xSql = xSql & "And	 M_ｷｬﾝﾍﾟｰﾝ設定詳細.店舗CD = " & aplngTenpoCd
	end if
	
	xSql = xSql & " and   M_ｷｬﾝﾍﾟｰﾝ設定.開始日 < '" & apstrSysDate & "' "
	xSql = xSql & ") "
	xSql = xSql & "Order by M_ｷｬﾝﾍﾟｰﾝ設定.終了日 desc,M_ｷｬﾝﾍﾟｰﾝ設定.開始日 desc,M_ｷｬﾝﾍﾟｰﾝ設定.ｷｬﾝﾍﾟｰﾝCD "
 
	Select Case cfMkArraySearchData(xSql,xCnt,apstrCampaignData,false)
	Case SQL_NG
		'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetCampaignNm(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		exit function
	Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		exit function
	Case SQL_SUCCESS
	End Select

	afGetcampaignNm = True

End Function
%>
<%
function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
	
	Select Case cfGetKijunbi(aplngKigyoCd,apstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & Err.Description, "Error", Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select	
	
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    apstrSysDate = Left(cfSetDatetime(), 10)
    
	afGetHiduke = true

End function
%>
<%
Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim aplngIdx

	if (apintFcKbn = 0) then 
	'本部・店舗起動時
	
		'キャンペーン名
		apStrCampaignNm = apstrCampaignData(1,0)
		'開始日
		apintYearF = cint(left(apstrCampaignData(2,0),4))
		apintMonthF = cint(mid(apstrCampaignData(2,0),6,2))
		apintDateF = cint(right(apstrCampaignData(2,0),2))
		'終了日
		apintYearT = cint(left(apstrCampaignData(3,0),4))
		apintMonthT = cint(mid(apstrCampaignData(3,0),6,2))
		apintDateT = cint(right(apstrCampaignData(3,0),2))
		
	else
	'ｼﾞｰ・ｻﾞｰ・SVR起動時
	
		'キャンペーン名
		apStrCampaignNm = "キャンペーンを選択してください"
		'開始日
		apintYearF = cint(left(apstrSysDate,4))
		apintMonthF = cint(mid(apstrSysDate,6,2))
		apintDateF = cint(right(apstrSysDate,2))
		
		'終了日
		apintYearT = cint(left(apstrSysDate,4))
		apintMonthT = cint(mid(apstrSysDate,6,2))
		apintDateT = cint(right(apstrSysDate,2))
		
	end if

%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
	<table width="715px" align="left" class="tbl_radius tbl_border">
	<colgroup>
		<col width="185px" />
		<col />
	</colgroup>  
  
	<!-- キャンペーン名 -->
	<tr>
		<td class="cell_header_search cell_select_header CampaignSearchAreaOpener" width="120px">キャンペーン名
			<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>

		<td nowrap height="20px" class="cell_field">
			<label id="lblCampaignNm"><%=apStrCampaignNm%></label>
		</td>
		<input type="hidden" name="hidCampaignCd" id="hidCampaignCd" value="<%=apstrCampaignData(0,0)%>">
		<input type="hidden" name="hidCampaignDateF" id="hidCampaignDateF" value="<%=apstrCampaignData(2,0)%>">
		<input type="hidden" name="hidCampaignDateT" id="hidCampaignDateT" value="<%=apstrCampaignData(3,0)%>">
		<input type="hidden" name="hidReqKigyoCd" id="hidReqKigyoCd" value="<%=aplngKigyoCd%>">
		<input type="hidden" name="hidCampaignNm" id="hidCampaignNm" value="<%=apStrCampaignNm%>">
	</tr>
	
	<!-- 期間指定 -->
	<tr>
		<td class="common_search_cell_header" rowspan=2>期間指定</td>

		<td class="cell_field cell_select_field">
			<%'期間選択ラジオボタン(1:単日指定 2:範囲指定)
			call csDateKikanHtml(2)
			%>
		</td>			

	</tr>
	<tr>
		<td class="cell_field cell_select_field">
			<!-- ■FROM■ -->
			<span id="idTargetKikanArea_From">
				<!-- 年 -->
				<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value='<%=apintYearF%>' maxlength="4" onchange="afGetYoubi_F();">年
				<!--月-->
				<select size="1" id="idFromMonth" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
				<%
				for aplngIdx = 1 to  12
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
				<select size="1" id="idFromDay" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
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
				<font id="idFromYoubi"></font>&nbsp;
				<!-- カレンダー -->
				<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象From', '', afGetYoubi_F, '1900', '2999', 200, 100);">
				<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			～
			<!-- ■TO■ -->
			<span id="idTargetKikanArea_To">

				<!-- 年 -->
				<input type="text" id="idToYear" name="selToYear" class="txtNum4" value='<%=apintYearT%>' maxlength="4" onchange="afGetYoubi_T();">年
				<!--月-->
				<select size="1" id="idToMonth" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_T();">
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
				<select size="1" id="idToDay" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_T();">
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
				<font id="idToYoubi"></font>&nbsp;
				<!-- カレンダー -->
				<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
					onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '対象To', '', cfGetYoubi_To, '1900', '2999', 200, 100);">
				<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			
		</td>
	</tr>
	<% if (apintKbn = "1") then '店舗ﾛｸﾞｲﾝ時以外表示 %>
	<!-- キャンペーン登録店舗名 -->
	<tr>
		<td class="cell_header_search TenpoSearchAreaOpenerC" style="height:60px;">
			キャンペーン登録店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
		</td>
		<td class="cell_field cell_select_field">
			<select id="idTenpoSelector_c" name="selTenpo" class="sel_100per" size="3" multiple>
			</select>
		</td>
	</tr>
	
	<!-- 出力パターン -->
	<tr>
		<td class="common_search_cell_header">出力パターン</td>
		<td class="cell_field cell_select_field">
			<input type="radio" value="0" name="rdoPattern" id="rdoPattern_1" checked >
			<label for="rdoPattern_1">店舗/メニュー</label>
			<input type="radio" value="1" name="rdoPattern" id="rdoPattern_2" >
			<label for="rdoPattern_2">メニュー/店舗</label>
			<input type="radio" value="2" name="rdoPattern" id="rdoPattern_3" >
			<label for="rdoPattern_3">メニュー計</label>
		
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
			     onclick="asjFrmKensakuReset();" />
			</td>
		</tr>
	</table>	
</td></tr>
</table>


	<input type="hidden" name="hidTenpoKbn" value="<%=apintKbn%>">
	<input type="hidden" name="hidFcKbn" value="<%=apintFcKbn%>">
	<input type="hidden" name="hidOutputPtn">
	
<!-- 店舗ﾛｸﾞｲﾝ時のみ設定 -->
<% If CInt(apintKbn) <> 1 Then %>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
	<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
	<input type="hidden" name="rdoPattern" value="2">
<% End If %>
		

</form>

<div id="divDispCampaignListArea" class="PopupWrapper common_search_background" style="width:450px; height:auto;">
	<%'キャンペーン検索画面を呼出
		call asEditSearchHTML()
	%>
</div> 

<%
End Sub
%>

<%
Sub asEditSearchHTML()
'************************************************************************
'*  関数名		: Sub asEditSearchHTML()
'*  機能概要	: キャンペーン検索画面のHTMLを作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴　	: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
Dim aplngIdx
Dim xKigyoNm
%>

	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">キャンペーン選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
		
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmSearchCampaign" id="idFrmSearchCampaign">
			<table class="TenpoSearchArea_SearchTable" style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">キャンペーン検索</td>
			</tr>
			<tr>
				<td width="180px" class="common_search_cell_header">
					表示件数
				</td>
				<td width="*" class="common_search_cell_field">
					<select size="1" id="selSearch_DispMaxCnt" name="selSearch_DispMaxCnt" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>

		<% if (apintFcKbn = 1) or (apintFcKbn = 2) then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、店舗のﾏﾙﾁｾﾚｸﾄ表示 
			if apintFcKbn = 1 then
			'FCｻﾞｰ
				xKigyoNm = "企業名(R)"
			else
			'FCｼﾞｰ
				xKigyoNm = "企業名(E)"
			end if
		%>
			<tr>
				<td class="common_search_cell_header" nowrap><% = xKigyoNm %></td>
				<td class="common_search_cell_field" nowrap>
					<select id="idKigyoSelector" name="selKigyoList" style="width:300px;"></select>
					<input type="hidden" id="idSelect_Kigyo_FlagNoSelect" name="Select_Kigyo_FlagNoSelect" value="0">
				</td>	
			</tr>
		<% else %>
			<input type="hidden" id="selKigyoCd" name="selKigyoList" value="<% = aplngKigyoCd %>">
		<% end if %>
			<tr>
				<td class="common_search_cell_header" rowspan=2 nowrap>キャンペーン期間</td>
				<td class="common_search_cell_field" nowrap>
				
				<span id="idTargetKikanArea_From_C">
					<!-- ■FROM■ -->
					<!-- 年 -->
					<input type="text" id="idFromYear_C" name="selFromYear" class="txtNum4" value='<%=datepart("yyyy",apstrSysDate)%>' onchange="afGetYoubi_CF();" maxlength="4">年
					<!--月-->
					<select size="1" id="idFromMonth_C" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_CF();">
					<%
					apintMonthF = cint(mid(apstrSysDate,6,2))
		
					for aplngIdx = 1 to  12
							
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
					<select size="1" id="idFromDay_C" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_CF();">
					<%
					apintDateF = cint(right(apstrSysDate,2))
		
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
					<font id="idFromYoubi_C"></font>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idFromYear_C', 'idFromMonth_C', 'idFromDay_C', '対象From', '', afGetYoubi_CF, '1900', '2999', 200, 100);">
					<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
					～			
				</span>
				</td>	
			</tr>

			<tr>
				<td class="common_search_cell_field" nowrap>
					<!-- ■TO■ -->
					<!-- 年 -->
					<input type="text" id="idToYear_C" name="selToYear" class="txtNum4" value='' onchange="afGetYoubi_CT();" maxlength="4">年
					<!--月-->
					<select size="1" id="idToMonth_C" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_CT();">
						<option value="0" selected></option>
						<%for aplngIdx = 1 to 12%>
							<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option>
						<%next %>
					</select>
					月
					<!--日-->
					<select size="1" id="idToDay_C" name="selToDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_CT();">
						<option value="0" selected></option>
						<%for aplngIdx = 1 to 31%>
							<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option>
						<%next %>
					
					</select>
					日
					<!--曜日-->
					<font id="idToYoubi_C"></font>&nbsp;
					<!-- カレンダー -->
					<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idToYear_C', 'idToMonth_C', 'idToDay_C', '対象To', '', afGetYoubi_CT, '1900', '2999', 200, 100);">
					<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
				</td>	
			</tr>
			
			<tr>
				<td class="common_search_cell_header" nowrap>
					キャンペーンコード
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="8" class="txtNum8">
					～
					<input type="text" name="txtCodeTo" maxlength="8" class="txtNum8">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					キャンペーン名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtName" style="width:200px;">＊
				</td>
			</tr>
			<% if (apintKbn = "1") then '店舗ﾛｸﾞｲﾝ時以外表示 %>
				<tr>
					<td class="common_search_cell_header" nowrap>店舗名</td>
					<td class="common_search_cell_field" nowrap>
						<select id="idTenpoSelector" name="selTenpo" style="width:300px;"></select>
						<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
					</td>	
				</tr>				
			<% else %>
				<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
			<% end if %>
			
			</table>
			<div style="clear:both;">
			</div>
			
	<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
		<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
		<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
		<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
		<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= 0%>">
		<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
		<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	　	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmSearchCampaign">

		</form>
		
		<%'Ajax待ち画像%>
		<div id="idAjaxWaitGif_C" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="search_divMeisaiBlock" style="width:100%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idCampaignSearchArea_CommandWrapper_C" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" id= "imgSubClear_c" class="img_button" onclick="asjClearSubWin(2);" >
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" id="imgSubSearch_c" class="img_button" onclick="asjSearch_Begin(0, 0);" >
			</td>
		</tr>
		</table>
	</div>

<%
End Sub
%>


<%
Sub asCreateTenpoSearchHtml()
'************************************************************************
'*  関数名		: Sub csCreateTenpoSearchHtml()
'*  機能概要	: 店舗検索画面のHTMLを作成
'*  引数		: 無し
'*  備考		: 
'*  更新履歴　	: Rev12.5.01 新規作成 by 佐藤
'************************************************************************
%>

<div id="idTenpoSearchArea_C" class="PopupWrapper common_search_background" style="width:400px; height:auto;">
	
	<%'タイトル部%>
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;">店舗選択</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" class="img_button PopupCloser" style="float:right;">
		<div style="clear:both;">
		</div>
	</div>
		
	<%'検索条件入力部%>
	<div style="width:100%; text-align:left;">
		<form name="frmTenpoListSearch">
			<table class="TenpoSearchArea_SearchTable" style="width:100%; float:left;">
			<tr>
				<td colspan="2" class="common_search_cell_header">店舗検索</td>
			</tr>
			<tr>
				<td width="80px" class="common_search_cell_header">
					表示件数
				</td>
				<td width="*" class="common_search_cell_field">
					<select size="1" id="selDispNum" name="selDispNum" class="selNum2">
						<option value="5">5</option>
						<option value="10" selected>10</option>
						<option value="15">15</option>
						<option value="20">20</option>
						<option value="25">25</option>
					</select>件
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					コード
				</td>
				<td class="common_search_cell_field">
					<input type="text" name="txtCodeFrom" maxlength="4" class="txtNum4">
					～
					<input type="text" name="txtCodeTo" maxlength="4" class="txtNum4">
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header">
					名称
				</td>
				<td class="common_search_cell_field">
					＊<input type="text" name="txtName" style="width:200px;">＊
				</td>
			</tr>
			</table>
			<div style="clear:both;">
			</div>
		</form>
		
		<%'Ajax待ち画像%>
		<div id="idAjaxWaitGif" style="position:absolute; top:100px; left:175px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>
		
	</div>
		
	<%'明細部%>
	<div id="idTenpoSearchArea_MeisaiWrapper" style="width:100%;">
	</div>

	<%'コマンドボタン部%>
	<div id="idTenpoSearchArea_CommandWrapper" style="width:100%; height:30px;">
		<table width="100%">
		<tr>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_CLEAR%>" id= "imgSubClear_t" class="img_button" onclick="document.frmTenpoListSearch.reset();">
			</td>
			<td width="50%" align="center">
				<img src="<% = G_CON_IMG_BTN_SUB_SEARCH%>" id="imgSubSearch_t" class="img_button" onclick="if(cfFcTenpoSelectInputCheck() == true){afExecuteTenpoSearch(0, 0);}">
			</td>
		</tr>
		</table>
	</div>
	
</div>

<%
End Sub
%>


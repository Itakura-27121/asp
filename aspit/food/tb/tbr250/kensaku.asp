<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応 by 高木
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************

'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrSysDate				'ｼｽﾃﾑ日付

Dim apintKbn					'店舗区分
Dim apstrGetudo					'月度

Dim apstrGetudoDateF			'月度開始日
Dim apstrGetudoDateT			'月度終了日

Dim apstrKitenbi				'基点日

Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

dim apintYear
dim apintMonth
dim apintDate

'===================
Dim aparrCategoryList()
Dim aparrWarningList()

'画面遷移用
Dim apintPageMove		'画面遷移（0:メニューからの遷移、1:別画面からの遷移、2:戻るボタンによる遷移）
Dim aplngselKigyoCd		'選択企業CD
Dim aplngselTenpoCd		'選択店舗D
Dim apintShowShainKbn	'社員区分
Dim apintKikanJyoken
Dim agintJugyoinCd		'従業員CD
Dim apintDispKbn		'表示区分

Dim apstrSelDate		'開始日

Dim apstrSelDateF		'開始日
Dim apstrSelDateT		'終了日
Dim apstrSelGetudo		'月度



Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応 by 高木
'************************************************************************
Dim xDateYF
Dim xDateMF
Dim xDateDF
Dim xDateYT
Dim xDateMT
Dim xDateDT		

	apintPageMove = Request("hidPageMove")
	
	'■初期値セット
	apintDispKbn = 1		'-- 表示区分（=勤怠）
	
	if (apintPageMove = "1") then
	'画面遷移時
	
		apintKikanJyoken = cfTryCInt(Trim(CStr(Request("hidSearchJyoken"))), "0")
		
		
		xDateYF = Request("hidFromY")
		xDateMF = Request("hidFromM")
		xDateDF = Request("hidFromD")
		
		xDateYT = Request("hidToY")
		xDateMT = Request("hidToM")
		xDateDT = Request("hidToD")
				
		select case Cint(apintKikanJyoken)
		case 0
			'日付指定
			apstrSelDateF = xDateYF & "/" & xDateMF & "/" & xDateDF
		case 1
			'月度指定
			apstrSelGetudo = xDateYF & "/" & xDateMF
		case 2
			'範囲指定
			apstrSelDateF = xDateYF & "/" & xDateMF & "/" & xDateDF
			apstrSelDateT = xDateYT & "/" & xDateMT & "/" & xDateDT
		end select
			
		aplngselKigyoCd		= Request("hidKigyoCd")
		aplngselTenpoCd		= Request("hidTenpo")
		apintShowShainKbn	= cfTryCInt(Trim(CStr(Request("hidShainKbn"))), "2")
		agintJugyoinCd		= Request("hidShainCd")
		apintDispKbn		= cfTryCInt(Trim(CStr(Request("hidDispKbn"))), "1")
		

	elseif (apintPageMove = "2") then
	'戻るボタンによる遷移
		
		Call apPageInfomation.SetStringPageInfo(Request("hidBackInfo"))
		
		apintKikanJyoken	= cfTryCInt(cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("hidSearchJyoken"))), cfNullToDefault(Trim(Request.Cookies("kKensakuJoken")), "0")), 0)
		
		xDateYF				= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("FromY"))), Left(apstrGetudoDateF, 4))
		xDateMF				= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("FromM"))), Mid(apstrGetudoDateF, 6, 2))
		xDateDF				= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("FromD"))), Right(apstrGetudoDateF, 2))
		
		xDateYT				= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("ToY"))), Left(apstrGetudoDateT, 4))
		xDateMT				= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("ToM"))), Mid(apstrGetudoDateT, 6, 2))
		xDateDT				= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("ToD"))), Right(apstrGetudoDateT, 2))

		select case Cint(apintKikanJyoken)
		case 0
		'日付指定
			apstrSelDateF = xDateYF & "/" & xDateMF & "/" & xDateDF
		
		case 1
		'月度指定
			apstrSelGetudo = xDateYF & "/" & xDateMF
			
		case 2
		'範囲指定
			apstrSelDateF = xDateYF & "/" & xDateMF & "/" & xDateDF
			apstrSelDateT = xDateYT & "/" & xDateMT & "/" & xDateDT
		
		end select
		
		aplngselKigyoCd		= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("Kigyo"))), "0")
		aplngselTenpoCd		= cfNullToDefault(Trim(CStr(apPageInfomation.GetItem("Tenpo"))), "0")
		
		apintShowShainKbn	= cfTryCInt(Trim(CStr(apPageInfomation.GetItem("ShowShainKbn"))), "2")
		agintJugyoinCd		= Trim(CStr(apPageInfomation.GetItem("ShainCd")))
		apintDispKbn		= cfTryCInt(Trim(CStr(apPageInfomation.GetItem("DispKbn"))), "1")
	end if
	
	'ページ情報設定
	Call apPageInfomation.SetItem("KikanJyoken", apintKikanJyoken)
	Call apPageInfomation.SetItem("FromY", xDateYF)
	Call apPageInfomation.SetItem("FromM", xDateMF)
	Call apPageInfomation.SetItem("FromD", xDateDF)
	Call apPageInfomation.SetItem("ToY", xDateYT)
	Call apPageInfomation.SetItem("ToM", xDateMT)
	Call apPageInfomation.SetItem("ToD", xDateDT)
	Call apPageInfomation.SetItem("Kigyo", aplngselKigyoCd)
	Call apPageInfomation.SetItem("Tenpo", aplngselTenpoCd)
	Call apPageInfomation.SetItem("ShowShainKbn", apintShowShainKbn)
	Call apPageInfomation.SetItem("ShainCd", agintJugyoinCd)
	Call apPageInfomation.SetItem("DispKbn", apintDispKbn)
	
	'HTML作成
	call asKensakuMakeHTML

End Sub


function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.10 新規作成 by 佐藤
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xintKensu				'件数
	Dim xstrData()				'決算ﾃﾞｰﾀ
	Dim xKigyoCd

	Select Case cfGetKijunbi(aplngKigyoCd,apstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & Err.Description, "Error", Session("PROCID"))
		call asEditError(P_CON_ERR_SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asEditError(P_CON_ERR_KIGYO)
		exit function
	case SQL_SUCCESS
	end select	
	
    'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    apstrSysDate = Left(cfSetDatetime(), 10)
    
	apintYear = cint(left(apstrSysDate,4))
	apintMonth = cint(mid(apstrSysDate,6,2))
	apintDate = cint(right(apstrSysDate,2))
	
    xSql = "SELECT 締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aplngKigyoCd

    Select Case cfMkArraySearchData(xSql, xintKensu, xstrData, False)
    Case SQL_NG
    'エラー
       Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
       apintErrFlg = P_CON_ERR_SQL_NG
       Exit Function
	Case SQL_DATA_NONE
	'ﾃﾞｰﾀ無し    
 		If (apintFcKbn = "0") Then
		'通常時はｴﾗｰ処理
			apintErrFlg = P_CON_ERR_SQL_NG
			Exit Function
		Else
		'ｼﾞｰ・ｻﾞｰ・SVR時は企業ﾏｽﾀの日付を設定
		
			xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aplngKigyoCd
			
			Select Case cfMkArraySearchData(xSql, xintKensu, xstrData, False)
			Case SQL_NG
			'エラー
			   Call csOutputLogTxt(Err.Number, "afGetHiduke(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPGID)
			   apintErrFlg = P_CON_ERR_SQL_NG
			   Exit Function
			   
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し 
			   apintErrFlg = P_CON_ERR_SQL_NG
			   Exit Function
			  
			Case SQL_SUCCESS
			'ﾃﾞｰﾀ有り 
				'当月度を検索
				call csGetGetudo(apstrSysDate,xstrData(0,0),xstrData(1,0),apstrGetudo)	'月度取得
				call csGetGetudoDate(apstrGetudo,xstrData(0,0),xstrData(1,0),apstrGetudoDateF,apstrGetudoDateT) '月度開始日・月度終了日取得
			
			End Select
			
		End If   
    
 	Case SQL_SUCCESS
	'ﾃﾞｰﾀ有り   
    
 		'当月度を検索
		call csGetGetudo(apstrSysDate,xstrData(0,0),xstrData(1,0),apstrGetudo)	'月度取得
		call csGetGetudoDate(apstrGetudo,xstrData(0,0),xstrData(1,0),apstrGetudoDateF,apstrGetudoDateT) '月度開始日・月度終了日取得
    
    End Select
    
	afGetHiduke = true

End function


Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応 by 高木
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
Dim xlngselKigyoCd
Dim xlngselTenpoCd
Dim aplngIdx
Dim xKigyoNm
'======
Dim xIdx_Category			'カテゴリ名称Idx
Dim xIdx					'警告詳細Idx
Dim xintKeepCategoryCD		'保持用カテゴリCD
Dim xIdx_Default			'警告詳細初期値
Dim xRowspan_WorningDisp	'警告表示条件


'初期値
	xintKeepCategoryCD = 0
	xIdx_Default = 0

	If (cfTryCInt(Trim(CStr(Request("hidPageMove"))), 0) = 1) or (cfTryCInt(Trim(CStr(Request("hidPageMove"))), 0) = 2) Then
		xlngselKigyoCd = aplngselKigyoCd
		xlngselTenpoCd = aplngselTenpoCd
	Else
		xlngselKigyoCd = ""
		xlngselTenpoCd = ""
	End If
	If False Then
		'調査用
		Response.Write "<ul>"
		Response.Write "<li>xlngselKigyoCd=" & xlngselKigyoCd & "</li>"
		Response.Write "<li>xlngselTenpoCd=" & xlngselTenpoCd & "</li>"
		Response.Write "<li>aplngselKigyoCd=" & aplngselKigyoCd & "</li>"
		Response.Write "<li>aplngselTenpoCd=" & aplngselTenpoCd & "</li>"
		Response.Write "<li>apintShowShainKbn=" & apintShowShainKbn & "</li>"
		Response.Write "<li>agintJugyoinCd=" & agintJugyoinCd & "</li>"
		Response.Write "<li>apintDispKbn=" & apintDispKbn & "</li>"
		Response.Write "<li>Request(""hidKigyoCd"")=" & Request("hidKigyoCd") & "</li>"
		Response.Write "<li>Request(""hidTenpo"")=" & Request("hidTenpo") & "</li>"
		Response.Write "<li>Request(""hidShainKbn"")=" & Request("hidShainKbn") & "</li>"
		Response.Write "<li>Request(""hidShainCd"")=" & Request("hidShainCd") & "</li>"
		Response.Write "<li>Request(""hidDispKbn"")=" & Request("hidDispKbn") & "</li>"
		Response.Write "<li>Request(""hidBackInfo"")=" & Request("hidBackInfo") & "</li>"
		Response.Write "</ul>"
	End If
%>
<!--HTML本文開始-->

<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
	<table width="900px" align="left" class="tbl_radius tbl_border">
	<colgroup>
		<col width="120px" />
		<col width="320px" />
		<col width="120px" />
		<col width="230px" />
	</colgroup>  

	
	<!-- 期間指定 -->
	<tr>
		<td class="cell_header">検索条件</td>

		<td class="cell_field" colspan="3">
			<input type="radio" value="0" name="rdoSearch" id="rdoSearch_0" checked>
			<label for="rdoSearch_0">対象日付指定</label>
			<input type="radio" value="1" name="rdoSearch" id="rdoSearch_1">
			<label for="rdoSearch_1">対象月度指定</label>
			<input type="radio" value="2" name="rdoSearch" id="rdoSearch_2">
			<label for="rdoSearch_2">範囲指定</label>
		</td>			

	</tr>
	<!-- 表示区分 -->
	<tr>
		<td class="cell_header">表示区分</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="0" name="rdoDispKbn" id="rdoDispKbn_0" <%= cfCompareToChecked(apintDispKbn, 0) %>>
			<label for="rdoDispKbn_0">シフト</label>
			<input type="radio" value="1" name="rdoDispKbn" id="rdoDispKbn_1" <%= cfCompareToChecked(apintDispKbn, 1) %>>
			<label for="rdoDispKbn_1">勤怠</label>
			<input type="radio" value="2" name="rdoDispKbn" id="rdoDispKbn_2" <%= cfCompareToChecked(apintDispKbn, 2) %>>
			<label for="rdoDispKbn_2">エラー</label>
		</td>
	</tr>		
	<tr>
		<td class="cell_header">対象期間</td>
		<td class="cell_field cell_select_field" colspan="3">
		
		
			<!-- ■FROM■ -->
			<span id="idTargetKikanArea_From">
				<!-- 年 -->
				<% '管理者の場合はテキストボックス%>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<input type="text" id="idFromYear" name="selFromYear" class="txtNum4" value='<%=apintYear%>' maxlength="4" onchange="afGetYoubi_F();">
				<%else%>
				    <select size="1" id="idFromYear" name="selFromYear" style="HEIGHT: 20px; WIDTH: 60px" onchange="afGetYoubi_F();">
					<%
					for aplngIdx = apintYear - 2 to  apintYear + 1
						if aplngIdx = apintYear then%>
							<option value="<%= aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if
					next 
					%>
					</select>

				<%end if%>				
				年
				
				<!--月-->
				<select size="1" id="idFromMonth" name="selFromMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
				<%

				
				for aplngIdx = 1 to 12
					if aplngIdx = apintMonth then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 				
				%>
				</select>
				月<span id="idTargetKikanArea_From_Gatsudo">度</span>
				
				<!--日-->
				<span id="idTargetKikanArea_From_Day">
				<select size="1" id="idFromDay" name="selFromDay" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_F();">
				<%
				for aplngIdx = 1 to 31
					if aplngIdx = apintDate then%>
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
				<span id="idFromYoubi"></span>&nbsp;
				<!-- カレンダー -->
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象期間From', '', afGetYoubi_F, '1900', '2999', 200, 100);">
				<%else%>	
					<img id="idCalenderFrom1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idFromYear', 'idFromMonth', 'idFromDay', '対象期間From', '', afGetYoubi_F, '<%= apintYear - 2%>', '<%= apintYear + 1%>', 200, 100);">
				<%end if%>	
				<img id="idCalenderFrom2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
				</span>
			</span>
			
			<!-- ■TO■ -->
			<span id="idTargetKikanArea_To" style="display:none">
			～
				<!-- 年 -->
				<% '管理者の場合はテキストボックス%>
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<input type="text" id="idToYear" name="selToYear" class="txtNum4" value='<%=apintYear%>' maxlength="4" onchange="afGetYoubi_T();">
				<%else%>
				    <select size="1" id="idToYear" name="selToYear" style="HEIGHT: 20px; WIDTH: 60px" onchange="afGetYoubi_T();">
					<%
					for aplngIdx = apintYear - 2 to  apintYear + 1
						if aplngIdx = apintYear then%>
							<option value="<%= aplngIdx%>" selected><%=aplngIdx%></option>
						<%else%>
							<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
						end if
					next 
					%>
					</select>

				<%end if%>				
				年				
				
				<!--月-->
				<select size="1" id="idToMonth" name="selToMonth" style="HEIGHT: 20px; WIDTH: 50px" onchange="afGetYoubi_T();">
				<%
		
				for aplngIdx = 1 to  12
					if aplngIdx = apintMonth then%>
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
					if aplngIdx = apintDate then%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>
				日
				<!--曜日-->
				<span id="idToYoubi"></span>&nbsp;
				<!-- カレンダー -->
				<% if Trim(CStr(Session("ComType"))) = 1 then %>
					<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '対象期間To', '', afGetYoubi_T, '1900', '2999', 200, 100);">
				<%else%>
					<img id="idCalenderTo1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
						onclick="csSetCalender('idToYear', 'idToMonth', 'idToDay', '対象期間To', '', afGetYoubi_T, '<%= apintYear - 2%>', '<%= apintYear + 1%>', 200, 100);">
				<%end if%>
				<img id="idCalenderTo2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
			
			</span>
			
		</td>
	</tr>
	<% if (apintFcKbn = 1) or (apintFcKbn = 2) then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、店舗のﾏﾙﾁｾﾚｸﾄ表示 %>
	<tr>
		<% if apintFcKbn = 1 then	
			'FCｻﾞｰ
				xKigyoNm = "企業名(R)"
			elseIf apintFcKbn = 2 then	
			'FCｼﾞｰ
				xKigyoNm = "企業名(E)"
			end if
		 %>		 		
		<!-- 企業名 -->
		<td class="cell_header"><% = xKigyoNm %></td>
		<td class="cell_field" colspan="3">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_InitValue" value="<% = xlngselKigyoCd %>">
		</td>	
	</tr>
	<% elseif (apintFcKbn = 0) then %>
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= aplngKigyoCd %>">
	
	<% else %>
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
	<% end if %>	
	
	<% if (apintKbn <> CON_TENPO) then '店舗ﾛｸﾞｲﾝ時ﾏﾙﾁｾﾚｸﾄ非表示 %>
		<tr>
			<td class="cell_header_search cell_select_header TenpoSearchAreaOpener">
			  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td class="cell_field cell_select_field" colspan="3">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per">
				</select>
				<input type="hidden" id="idSelect_Tenpo_InitValue" value="<% = xlngselTenpoCd %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">

			</td>	
		</tr>
	<% else %>
		<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
	<% end if %>
	
	<tr>
		<!-- 従業員区分 -->
		<td class="cell_header">従業員区分</td>
		<td class="cell_field">
			<input type="radio" value="0" name="rdoJugyoin" id="rdoJugyoin_0">
			<label for="rdoJugyoin_0">社員</label>
			<input type="radio" value="1" name="rdoJugyoin" id="rdoJugyoin_1">
			<label for="rdoJugyoin_1">PA</label>
			<input type="radio" value="2" name="rdoJugyoin" id="rdoJugyoin_2" checked>
			<label for="rdoJugyoin_2">全員</label>
		</td>
		<!-- 従業員 -->
		<td class="cell_header_search JugyoinSearchAreaOpener_Param">
			従業員
			<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
			<%'従業員検索レイヤー用hidden項目 %>
			<input type="hidden" class="Id_Label"	value="idJyugyoinName">
			<input type="hidden" class="Id_Value"	value="txtJyugyoin">
			<input type="hidden" class="Id_Kigyo"	value="idKigyoSelector">
			<input type="hidden" class="Id_Tenpo"	value="idTenpoSelector">
			<input type="hidden" class="LayerTop"	value="100">
			<input type="hidden" class="LayerLeft"	value="100">
		</td>
		<td class="cell_field">
			<div id="idJyugyoinArea">
				<input type="text" id="txtJyugyoin" name="txtJyugyoin" maxlength="8" class="txtNum8" />
				<span id="idJyugyoinName"></span>
			</div>

			<select id="idBusho2Selector" name="selBusho" class="sel_100per" size="4" style="margin:2px 0px;display:none">
			</select>
			<%'部署セレクト用hidden項目 %>
			<input type="hidden" id="idSelect_Busho2_InitValue">

		</td>	
	</tr>
	<!-- 表示順 -->
	<tr>
		<td class="cell_header">
			表示順
		</td>
		<td class="cell_field" colspan="3">
			<input type="radio" value="<%= P_CON_JUGYOINJUN%>" name="rdoHyojiJun" id="rdoHyojiJun_<%= P_CON_JUGYOINJUN%>">
			<label for="rdoHyojiJun_<%= P_CON_JUGYOINJUN%>">従業員順</label>
			<input type="radio" value="<%= P_CON_TAISYOKIKANJUN%>" name="rdoHyojiJun" id="rdoHyojiJun_<%= P_CON_TAISYOKIKANJUN%>">
			<label for="rdoHyojiJun_<%= P_CON_TAISYOKIKANJUN%>">対象期間順</label>
		</td>
	</tr>
	<!-- 警告表示条件  -->
	<%
   	If (Ubound(aparrCategoryList,2) Mod 2) = 0 Then
   		xRowspan_WorningDisp = Cint(Ubound(aparrCategoryList,2)) + 3
   	Else
   		xRowspan_WorningDisp = Cint(Ubound(aparrCategoryList,2)) + 2
    End If%>
	<tr>
		<td class="cell_header" rowspan="<%= xRowspan_WorningDisp%>">警告表示条件</td>
		<td class="cell_header_warningdisp" colspan="3">
			<img src="<% = G_CON_IMG_SELECT_NONSELECT %>" name="btnSelectNonSelect" alt="「未選択」選択" class="img_left img_button"/>
			<img src="<% = G_CON_IMG_SELECT_ALL %>" name="btnAllSelect" alt="「全て」選択" class="img_left img_button"/>
			<img src="<% = G_CON_IMG_HIDE_ALLJOKEN %>" name="btnHideAllJoken" alt="条件を全て非表示" class="img_right img_button"/>
			<img src="<% = G_CON_IMG_SHOW_ALLJOKEN %>" name="btnShowAllJoken" alt="条件を全て表示" class="img_right img_button"/>
		</td>
	</tr>
	<%For xIdx_Category = 0 To Ubound(aparrCategoryList,2) %>
		<tr>
			<td class="cell_header_warningdisp">
				<%= aparrCategoryList(0,xIdx_Category)%>
				<%If aparrCategoryList(2,xIdx_Category) Then%>【法令】<%End If%>
				<span id="lblWarningDisp_<%= aparrCategoryList(1,xIdx_Category)%>" name="lblWarningDisp"></span>
				<input type="hidden" id="hidCategoryCD_<%= xIdx_Category%>" value="<%= aparrCategoryList(1,xIdx_Category)%>">
			</td>
			<td class="cell_header_warningdisp" colspan="2">
				<img src="<%=G_CON_IMG_BTN_MINIMIZE_TB%>" name="btnMinimize" id="btnMinimize_<% = xIdx_Category %>" class="img_right img_button"
				    alt="検索条件の表示切替" onclick="afChangeWarningFieldDisp(<%= xIdx_Category%>);" />
				<%
				xIdx_Category = xIdx_Category + 1
				If xIdx_Category <= Ubound(aparrCategoryList,2) Then
				%>
					<%= aparrCategoryList(0,xIdx_Category)%>
					<%If aparrCategoryList(2,xIdx_Category) Then%>【法令】<%End If%>
					<span id="lblWarningDisp_<%= aparrCategoryList(1,xIdx_Category)%>" name="lblWarningDisp"></span>
					<input type="hidden" id="hidCategoryCD_<%= xIdx_Category%>" value="<%= aparrCategoryList(1,xIdx_Category)%>">
				<%
				End If%>
			</td>
		</tr>
		<tr >
			<td class="cell_field field_switch_<%=  Cint(xIdx_Category) - 1%> field_switch">
				<%
				xintKeepCategoryCD = aparrWarningList(2,xIdx_Default)
				%>
				<select id="selWarningDisp_<%= xintKeepCategoryCD%>" name="selWarningDisp" class="sel_100per sel_btnselect" size="3" multiple
						onchange="afSelectWarning(<%= xintKeepCategoryCD%>)">
					<option value="<% = P_CON_ALL_VALUE%>" selected><% = P_CON_ALL_NAME%></option>
					<option value="<% = P_CON_NONSELECT_VALUE%>"><% = P_CON_NONSELECT_NAME%></option>
					<%
					For xIdx = xIdx_Default To Ubound(aparrWarningList,2)%>
						<%
						If Cint(xintKeepCategoryCD) = Cint(aparrWarningList(2,xIdx)) Then 
							xIdx_Default = xIdx_Default + 1%>
							<option value="<%= aparrWarningList(0,xIdx)%>"><%= aparrWarningList(1,xIdx)%></option>
						<%
						Else
							Exit For
						End If
						%>
					<%
					Next%>
				</select>
			</td>
			<td class="cell_field field_switch_<%= Cint(xIdx_Category) - 1%> field_switch" colspan="2">
				<%
				If xIdx_Default <= Ubound(aparrWarningList,2) Then
					xintKeepCategoryCD = aparrWarningList(2,xIdx_Default)
				%>
				<select id="selWarningDisp_<%= xintKeepCategoryCD%>" name="selWarningDisp" class="sel_100per sel_btnselect" size="3" multiple
						onchange="afSelectWarning(<%= xintKeepCategoryCD%>)">
					<option value="<% = P_CON_ALL_VALUE%>" selected><% = P_CON_ALL_NAME%></option>
					<option value="<% = P_CON_NONSELECT_VALUE%>"><% = P_CON_NONSELECT_NAME%></option>
					<%
					For xIdx = xIdx_Default To Ubound(aparrWarningList,2)%>
						<%
						If Cint(xintKeepCategoryCD) = Cint(aparrWarningList(2,xIdx)) Then
							xIdx_Default = xIdx_Default + 1%>
							<option value="<%= aparrWarningList(0,xIdx)%>"><%= aparrWarningList(1,xIdx)%></option>
						<%
						Else
							Exit For
						End If
						%>
					<%
					Next%>
				</select>
				<%End If%>
			</td>
		</tr>
	<%Next%>
	</table>
</td></tr>
<tr><td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asjClearSubWin();" />
			</td>
		</tr>
	</table>	
</td></tr>
</table>


	<input type="hidden" name="hidTenpoKbn" value="<%=apintKbn%>">
	<input type="hidden" name="hidKitenbi" value="<%=apstrKitenbi%>">
	
	<input type="hidden" name="hidSysDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidGetudoDate" value="<%=apstrGetudo%>">
	<input type="hidden" name="hidGetudoDateF" value="<%=apstrGetudoDateF%>">
	<input type="hidden" name="hidGetudoDateT" value="<%=apstrGetudoDateT%>">
	
	<input type="hidden" name="hidPageMove" value="<%=apintPageMove%>">
	<%
	'-- 勤怠ﾎﾟｰﾀﾙから遷移時項目がないため、値をhiddenに保持（入力リセット用）
	%>
	<input type="hidden" id="hidShainKbn"	value="<%=apintShowShainKbn%>">     <%'従業員区分%>
	<input type="hidden" id="hidDispKbn"	value="<%=apintDispKbn%>">          <%'表示区分%>
	<input type="hidden" id="hidCheckSearchJoken" value="">                     <%'検索条件%>
	<input type="hidden" id="hidYearF"      value="">                           <%'年(From)%>
	<input type="hidden" id="hidMonthF"     value="">                           <%'月(From)%>
	<input type="hidden" id="hidDayF"       value="">                           <%'日(From)%>
	<input type="hidden" id="hidYearT"      value="">                           <%'年(To)%>
	<input type="hidden" id="hidMonthT"     value="">                           <%'月(To)%>
	<input type="hidden" id="hidDayT"       value="">                           <%'日(To)%>
	
	<input type="hidden" name="hidselDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidselGetudo" value="<%=apstrGetudo%>">
	<input type="hidden" name="hidselGetudoDateF" value="<%=apstrGetudoDateF%>">
	<input type="hidden" name="hidselGetudoDateT" value="<%=apstrGetudoDateT%>">
	
	
	<input type="hidden" id="hidSelectWarningCD" value="">
	<input type="hidden" id="hidHyojiJun"        value="">
	<input type="hidden" id="hidSelectWarningName" value="">
	<input type="hidden" id="hidCategoryListIdxCnt" value="<% = Ubound(aparrCategoryList,2)%>">
	
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPOALL%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitShow" value="afAjaxWaitShow" />
    <input type="hidden" id="idSelect_Common_Func_AjaxWaitHide" value="afAjaxWaitHide" />
    <input type="hidden" id="idSelect_Common_Func_EscapeSJIS"   value="afAjaxSearch_EscapeSJIS" />
	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">
	<%'カレンダーレイヤー用hidden項目%>
	<input type="hidden" id="idCalender_HideIdName" value="idDivMain">
	<%'従業員検索レイヤー用hidden項目 %>
	<input type="hidden" id="hidJyugyoinDefaultYear">
	<input type="hidden" id="hidJyugyoinDefaultMonth">
	<input type="hidden" id="hidJyugyoinDefaultDay">
	<input type="hidden" id="idSearch_Jyugyoin2_HideIdName"  value="divKensakuMeisai">

	<input type="hidden" id="idSearch_Jyugyoin2_LayerTop"    value="100">
	<input type="hidden" id="idSearch_Jyugyoin2_LayerLeft"   value="100">
	<input type="hidden" id="idSearch_Jyugyoin2ValueFieldId" value="txtJyugyoin">
	<input type="hidden" id="idSearch_Jyugyoin2NameFieldId"  value="idJyugyoinName">
	
	<input type="hidden" id="idSearch_Jyugyoin2DefaultYearFieldId"  value="hidJyugyoinDefaultYear">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultMonthFieldId" value="hidJyugyoinDefaultMonth">
	<input type="hidden" id="idSearch_Jyugyoin2DefaultDayFieldId"   value="hidJyugyoinDefaultDay">
</form>
<%
End Sub
%>

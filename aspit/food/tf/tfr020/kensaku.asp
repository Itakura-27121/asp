<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴　　　  : Rev 13.4.25 新規作成 by 佐藤
'*          　		: Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　		: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*                  : Rev 21.5.12 No.175 FC機能の強化 by 倉元
'*                  : Rev 23.3.24  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim aplngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim apstrSysDate				'ｼｽﾃﾑ日付
Dim apstrTargetDateFrom			'対象日付From
Dim apstrTargetDateTo			'対象日付To

Dim apintKessanDay					'決算日
Dim apintGatsudoFlg					'月度ﾌﾗｸﾞ 	

Dim apintKbn					'店舗区分
Dim apstrGetudo					'月度

Dim apstrKitenbi				'基点日

Dim aglngKHKbnFlg				'金額表示区分判定ﾌﾗｸﾞ
Dim apintFurikaeHyojiKbn        '社内間振替金額判定ﾌﾗｸﾞ
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名      : Sub asKensakuMain() 
'*  機能概要    : ﾒｲﾝ処理(検索条件ボックス表示)
'*  引数        : 無し
'*  備考        :
'*  更新履歴　　: Rev 13.4.25 新規作成 by 佐藤
'*          　　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
	
	'金額表示区分の表示フラグを取得
	If (afGetKinKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If	

	'社内間振替金額の表示フラグを取得
	If (afGetFurikaeHyouji = False) Then
		Call asErrorHTML
		Exit Sub
	End If	
	
	
	'HTML作成
	call asKensakuMakeHTML

End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 13.4.25 新規作成 by 佐藤
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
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


	If Not afGetTargetDate() Then
		Exit Function
	End If
    
	afGetHiduke = true

End function


Function afGetKinKbn()
'************************************************************************
'*  関数名　　: Function afGetKinKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分の表示フラグを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'*          　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
	Dim xSql
	Dim xstrTemp

	afGetKinKbn = False

	aglngKHKbnFlg = 0
	
	if (apintFcKbn = 1) then
		aglngKHKbnFlg = 0
	
	else
		'SQL文作成
		xSql = ""
		xSql = xSql & "SELECT 店舗CD,FC区分 "
		xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"
	
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
		xSql = xSql & "   AND FC区分 = 1"
		'SQL実行
		Select Case cfGetSearchData(xSql, xstrTemp, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetKinKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tfr020")
				agintError = 99
				Exit Function
			Case SQL_DATA_NONE
				aglngKHKbnFlg = 0
			Case SQL_SUCCESS
				aglngKHKbnFlg = 1
		End Select
	
	end if

	
	'正常終了
	afGetKinKbn = True

End Function


Function afGetTargetDate()
'************************************************************************
'*  関数名      : Function afGetTargetDate
'*  機能概要    : 対象日付を取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　  : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xShokiDate
	Dim apstrTemp()
	Dim apintTemp
	Dim apstrTempDay	
	
	afGetTargetDate = False

	xSql = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WITH(NOLOCK) WHERE 企業CD = " & aplngKigyoCd
	select case cfMkArraySearchData(xSql,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		exit function
	end select

	apstrTempDay=cfSetDatetime
	
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(1,0),apstrGetudo)	'月度取得
	Call csGetGetudoDate(apstrGetudo, apstrTemp(0,0), apstrTemp(1,0), apstrTargetDateFrom, "")
		
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT"
	If Trim(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " 店舗売上初期日付"
	Else
		xSql = xSql & " 売上初期日付"
	End If
	xSql = xSql & " FROM M_企業修正 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)           '企業CD, numeric(8,0)

	Select Case cfGetSearchData_Param(xSql, xParameterList, xShokiDate, "afGetTargetDate(default_vbs.asp)", "tfr020", false)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else	'-- SQL_SUCCESS
		
		apstrTargetDateTo = Format(dateadd("d", - xShokiDate, apstrSysDate),"yyyy/mm/dd")
	End Select	

	Set xParameterList = Nothing
	
	afGetTargetDate = True
	
End Function

Function afGetFurikaeHyouji()
'************************************************************************
'*  関数名      : Function afGetFurikaeHyouji()
'*  機能概要    : 社内間振替金額項目のフラグを取得
'*  引数        : 無し
'*  戻り値　　  : 無し
'*  備考        :
'*  更新履歴　　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
	Dim xSql
	Dim xstrTemp

	afGetFurikaeHyouji = False

	apintFurikaeHyojiKbn = 0

	'SQL文作成
		xSql = ""
		xSql = xSql & " SELECT 企業CD"
		xSql = xSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "

        Select Case apintFcKbn
        Case 0
	    '自企業の場合
		    xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
        Case 1
		'FCジー企業の場合
		    xSql = xSql & " WHERE 企業CD IN "
		    xSql = xSql & " (SELECT 表示企業CD "
		    xSql = xSql & " FROM MT_店舗選択表示_SEE WITH(NOLOCK) "
		    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
		    xSql = xSql & " AND 表示切替日 >= '" & apstrKitenbi & "' "
		    xSql = xSql & " AND 表示店舗区分 =  0 "
		    xSql = xSql & " GROUP BY 表示企業CD )"
        Case 2
		'FCザー企業の場合
		    xSql = xSql & " WHERE 企業CD IN "
		    xSql = xSql & " (SELECT 表示企業CD "
		    xSql = xSql & " FROM MT_店舗選択表示_SOR WITH(NOLOCK) "
		    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
		    xSql = xSql & " AND 表示切替日 >= '" & apstrKitenbi & "' "
		    xSql = xSql & " AND 表示店舗区分 =  0"
		    xSql = xSql & "  GROUP BY 表示企業CD ) "
        Case 3
		'SVR企業の場合
		    xSql = xSql & " WHERE 企業CD IN "
		    xSql = xSql & " (SELECT 表示企業CD "
		    xSql = xSql & " FROM MT_店舗選択表示_SVR WITH(NOLOCK) "
		    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & aplngKigyoCd
		    xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & Session("LogonId") & "' "
		    xSql = xSql & " AND 表示切替日 >= '" & apstrKitenbi & "' "
		    xSql = xSql & " AND 表示店舗区分 =  0 "
		    xSql = xSql & "  GROUP BY 表示企業CD ) "
		End Select

		'SQL実行
		Select Case cfGetSearchData(xSql, xstrTemp, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetFurikaeHyouji(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tfr020")
				agintError = 99
				Exit Function
			Case SQL_DATA_NONE
				apintFurikaeHyojiKbn = 0
			Case SQL_SUCCESS
				apintFurikaeHyojiKbn = 1
		End Select

	
	'正常終了
	afGetFurikaeHyouji = True

END Function

Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 13.4.25 新規作成 by 佐藤
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*              : Rev 21.5.12 No.175 FC機能の強化 by 倉元
'************************************************************************
Dim xKigyoNm
Dim aplngIdx
dim apintYear
dim apintMonth
Dim apstrSQL 

Dim kingakuKbn



	apintYear = year(apstrGetudo)
	apintMonth = month(apstrGetudo)
	
	kingakuKbn = 0
	If (apintKbn = "1" and aglngKHKbnFlg = "1") Then
		kingakuKbn = 1
	end if
	

%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
  <table width="780px" align="left" class="tbl_radius tbl_border">
    <colgroup>
        <col width="120px">
        <col width="320px">
        <%
        If (apintKbn = "1") Then
        %>
        <col width="90px">
        <col width="250px">
        <%
        End If
        %>
    </colgroup>
	<!-- 年月 -->
	<tr>
		<td class="cell_header" rowspan="3">対象期間</td>
		<td class="cell_field">
			<label for="rdoDateMode_1">
			<input type="radio" name="rdoDateMode" id="rdoDateMode_1" value="1" onclick="asChangeTargetDateMethod()" checked/>月度
			</label>
			<label for="rdoDateMode_2">
			<input type="radio" name="rdoDateMode" id="rdoDateMode_2" value="2" onclick="asChangeTargetDateMethod()"/>日付範囲指定
			</label>
		</td>

		
		<!-- 店舗セレクト -->
		<% if (apintKbn = "1") then '店舗ﾛｸﾞｲﾝ時ﾏﾙﾁｾﾚｸﾄ非表示 %>
			<% if (apintFcKbn = 0) or (apintFcKbn = 3) then%>
				<td rowspan="<%=8 + kingakuKbn + apintFurikaeHyojiKbn%>" class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
				  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
				</td>
				<td rowspan="<%=8 + kingakuKbn + apintFurikaeHyojiKbn%>" class="cell_field cell_select_field">
					<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%=15 + kingakuKbn + apintFurikaeHyojiKbn%>" multiple>
					</select>
					<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
					<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
					<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
					<input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"  name="Select_Tenpo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
					<% if (apintFcKbn = 0) then '本部・店舗ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ企業CD %>	
						<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
					<% Else 'SVRログイン時は企業CDは0 %>	
						<input type="hidden" name="selKigyoList" value="0">
					<% End If %>	
				</td>
			<% else %>
				<% if apintFcKbn = 1 then	
					'FCｻﾞｰ
						xKigyoNm = "企業名(R)"
					elseIf apintFcKbn = 2 then	
					'FCｼﾞｰ
						xKigyoNm = "企業名(E)"
					end if
				 %>		 		
				<!-- 企業名 -->
				<td class='cell_header' height="30px" nowrap><% = xKigyoNm %></td>
				<td class='cell_field' height="30px">
					<select id="idKigyoSelector" name="selKigyoList" class="sel_100per" style="display:none;"></select>
					<input type="hidden" id="idSelect_Kigyo_InitValue" name="Select_Kigyo_InitValue" value="<%=aplngKigyoCd%>">
					<input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"  name="Select_Kigyo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
				</td>	
			<% end if %>
		<% end if %>

	</tr>
	<tr>
		<td class="cell_field" >
			<div id="divFrom"  style="float:left;">		
	            <% If Trim(CStr(Session("ComType"))) = 1 Then %>
    	        <input type="text"  id="dateTargetDateFrom_Y" aspitdate="true"  class="txtNum4" 
    	            maxlength="4"  value="<%=cfYear(apstrTargetDateFrom) %>">年
	            <% Else %>				
				<select id="dateTargetDateFrom_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrTargetDateFrom), NULL) %>
				</select>年
				<% End If %>
				<select id="dateTargetDateFrom_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrTargetDateFrom), NULL) %>
				</select><label id="lblDateMode">月</label>
				<select id="dateTargetDateFrom_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apstrTargetDateFrom), NULL) %>
				</select><label id="lblDate">日</label>
				<span id="dateTargetDateFrom_W">　</span>
				<img name="imgTargetDateFrom_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" onclick="asShowCalender(1)"/>
				<label id="lblFromTo">～</label>　
            </div>
        </td>
		<!-- 店舗セレクト -->
		<% if (apintFcKbn = 1) or (apintFcKbn = 2) then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時、店舗のﾏﾙﾁｾﾚｸﾄ表示 %>
			<td rowspan="<%= 7 + kingakuKbn + apintFurikaeHyojiKbn%>" width="100px" class="cell_header_search cell_select_header TenpoSearchAreaOpener" nowrap>
			  店舗名<img src="<%= G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px">
			</td>
			<td rowspan="<%= 7 + kingakuKbn + apintFurikaeHyojiKbn%>"  width="300px" class="cell_field cell_select_field">
				<select id="idTenpoSelector" name="selTenpo" class="sel_100per" size="<%= 13 + kingakuKbn + apintFurikaeHyojiKbn%>" multiple>
				</select>
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<input type="hidden" id="idSearch_Tenpo_LayerTop"  name="Search_Tenpo_LayerTop"  value="100">
				<input type="hidden" id="idSearch_Tenpo_LayerLeft" name="Search_Tenpo_LayerLeft" value="100">
				<input type="hidden" id="idSelect_Tenpo_NoSelectLabelType"  name="Select_Tenpo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO) %>">
			</td>
		<% end if %>
    </tr>	
	<tr>
		<td  class="cell_field">
            <div id="divDateTo" style="float:left;">
				<% If Trim(CStr(Session("ComType"))) = 1 Then %>
				<input type="text"  id="dateTargetDateTo_Y" aspitdate="true"  class="txtNum4"
					maxlength="4"  value="<%=cfYear(apstrTargetDateTo) %>">年
				<% Else %>
				<select id="dateTargetDateTo_Y" aspitdate="true">
					<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrTargetDateTo), NULL) %>
				</select>年
				<% End If %>
				<select id="dateTargetDateTo_M" aspitdate="true">
					<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrTargetDateTo), NULL) %>
				</select>月
				<select id="dateTargetDateTo_D" aspitdate="true">
					<% Call csMakeNumberList(1, 31, 2, cfDay(apstrTargetDateTo), NULL) %>
				</select>日
				<span id="dateTargetDateTo_W">　</span>
				<img name="imgTargetDateTo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" onclick="asShowCalender(2)"/>			
			</div>
		</td>	
	</tr>	
	<tr>
		<!-- 経費表示区分 -->
		<td class="cell_header">経費表示区分</td>
		<td class="cell_field">
			<input type="radio" name="rdoKeihiHyoujiKbn" value="0" checked>予算
			<input type="radio" name="rdoKeihiHyoujiKbn" value="1">実績
		</td>
	</tr>
	<tr>
		<!-- 人件費表示区分 -->
		<td class="cell_header">人件費表示区分</td>
		<td class="cell_field">
			<input type="radio" name="rdoJinkenhiHyoujiKbn" value="0" checked>勤怠
			<input type="radio" name="rdoJinkenhiHyoujiKbn" value="1">経費
		</td>
	</tr>	
	<tr>
		<!-- 週計 -->
		<td class="cell_header">週計基点区分</td>
		<td class="cell_field">
			<input type="radio" name="rdoSyuuKei" value="0" checked>週初曜日
			<input type="radio" name="rdoSyuuKei" value="1">月初
		</td>
	</tr>	
	<%'----- 金額表示区分 -----%>
	<%If (apintFcKbn = "1") Then 'ｼﾞｰﾛｸﾞｲﾝ時 %>
		<input type="hidden" name="hidKingakuKbn" value="1">
	<%Else%>
		<%If (apintKbn = "1") Then%>
			<%If (aglngKHKbnFlg = 1) Then %>
				<tr>
					<td class="cell_header">金額表示区分</td>
					<td class="cell_field">
						<input type="radio" name="rdoKingakuKbn" onclick="asSetKingakuKbn(0)" value="0" checked>本部仕入金額
						<input type="radio" name="rdoKingakuKbn" onclick="asSetKingakuKbn(1)" value="1">店舗仕入金額
					</td>
				</tr>
				
				<input type="hidden" name="hidKingakuKbn">
			<%Else%>
				<input type="hidden" name="hidKingakuKbn" value="0">
			<%End If%>
		<%Else '店舗ﾛｸﾞｲﾝ時%>
			<input type="hidden" name="hidKingakuKbn" value="1">
		<%End If%>
	<%End If%>

	<!-- 交通費 -->
	<tr>
		<td class="cell_header">交通費表示</td>
		<td class="cell_field">
			<input type="radio" name="rdoKoutuuhi" value="0" checked>人件費に含む
			<input type="radio" name="rdoKoutuuhi" value="1">表示しない
		</td>
	</tr>
	<!-- ｶｳﾝﾄ金額 -->
	<tr>
		<td class="cell_header">カウント金額</td>
		<td class="cell_field">
			<input type="radio" name="rdoCountMoney" value="0" checked>人件費に含む
			<input type="radio" name="rdoCountMoney" value="1">表示しない
		</td>
	</tr>
    <%'----- 社内間振替金額 -----%>
		<%If (apintFurikaeHyojiKbn = 1) Then %>
			<tr>
				<td class="cell_header">社内間振替金額</td>
				<td class="cell_field">
					<input type="radio" name="rdoFurikae" onclick="asSetFurikaeKbn(0)" value="0" checked>仕入に含む
					<input type="radio" name="rdoFurikae" onclick="asSetFurikaeKbn(1)" value="1">表示しない
				</td>
			</tr>
                <input type="hidden" name="hidFurikae">
		<%Else%>
				<input type="hidden" name="hidFurikae" value="-1">
		<%End If%>	
	</table>
</td></tr>
<tr><td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="asInitialize(true);asjOnLoad('0');" />
			</td>
		</tr>
	</table>	
</td></tr>
</table>

	
<!-- hidden -->
	<input type="hidden" name="hidSelTenpo"		value="<%=aplngTenpoCd%>">
	<input type="hidden" name="hidSelKigyo"		value="<%=aplngKigyoCd%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintKbn%>">
	<input type="hidden" name="hidBaseDate" value="<%=apstrKitenbi%>">
	<input type="hidden" name="hidKingakuKbnDisp" value="<%=kingakuKbn%>">
	<input type="hidden" name="hidGatsudo"		value="<%=apstrGetudo%>">	
				
<!-- 店舗ﾛｸﾞｲﾝ時のみ設定 -->
<% If CInt(apintKbn) <> 1 Then %>
	<input type="hidden" name="selTenpo" value="<%= cfGetLogonTenpoIndex(apintFcKbn, aplngKigyoCd, aplngTenpoCd, apstrLogonId, True)%>">
	<input type="hidden" name="selKigyoList" value="<% = aplngKigyoCd %>">
<% End If %>
		
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= aplngKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPO%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenbi%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= aplngTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">

	<%'店舗検索レイヤー用hidden項目 %>
	<input type="hidden" id="idSelect_Tenpo_HideIdName"    name="Select_Tenpo_HideIdName"    value="divKensakuMeisai">

<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
 </form>
<%
End Sub
%>

<!-- kensaku.asp -->
<%
'************************************************************************
'*  ファイル名       : kensaku.asp
'*  機能概要         : 検索画面を表示
'*  備考             :
'*  更新履歴         : Rev 13.4.23 新規作成 by 江崎
'*                   : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'*          　      : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*                   : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                  : Rev 21.5.18  No.175 FC機能の強化  by 倉元
'************************************************************************
%>
<%
'************************************************************************
' 変数宣言
'************************************************************************
Dim apstrKingakuKbnDisp			'金額表示区分表示ﾌﾗｸﾞ【0:表示しない 1:表示する】
Dim apstrKingakuKbn				'金額表示区分
Dim apintFurikaeHyojiKbn        '社内間振替金額表示ﾌﾗｸﾞ【0:振替データなし 1:振替データあり】

%>

<%
Function afGetKitenbi()
'************************************************************************
'*  関数名     : Function afGetKitenbi()
'*  機能概要   : 基点日取得
'*  引数       : 無し
'*  戻り値     : True:成功、False:失敗
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql				'Sql文字列
Dim xStrTemp()			'SQL戻り値
Dim xIntTemp			'
Dim xDate				'システム日付
Dim xMonth				'当年等月度
Dim xEndDay				'月度終了日
Dim xResultCode

	afGetKitenbi = false

	'-----------------------------------------------
	'  企業情報の取得
	'-----------------------------------------------
	
	xSql = "SELECT " & _
		   "       決算日" & _
		   "      ,月度ﾌﾗｸﾞ" & _
		   "  FROM M_企業 WITH(NOLOCK)" & _
		   " WHERE 企業CD = " & apstrLogonKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xIntTemp, xStrTemp, "afGetKitenbi(kensaku.asp)", apstrPGID, false)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
	'検索データ無し
	'「企業マスタが登録されていません」
		aplngErrorCd = 1
		Exit Function
    Case Else
        'SQL_NG
		aplngErrorCd = xResultCode
		Exit Function
    End Select

	'システム日付を取得
	xDate = Left(cfSetDatetime(), 10)
	
	'月度取得
	Call csGetGetudo(xDate,xStrTemp(0,0),xStrTemp(1,0),xMonth)


	'-----------------------------------------------
	'  基点日の取得
	'-----------------------------------------------

	'月度取得(月度開始日が基点日となる)
	Call csGetGetudoDate(xMonth,xStrTemp(0,0),xStrTemp(1,0),apstrKitenDate,xEndDay)
	
	afGetKitenbi = true

End Function
%>

<%
Sub asKensakuMain()
'************************************************************************
'*  関数名　　  : Sub asKensakuMain() 
'*  機能概要　  : ﾒｲﾝ処理(検索部)
'*  引数　　　  : 無し
'*  備考　　　  :
'*  更新履歴　  : Rev 13.4.23 新規作成 by 江崎
'*          　  : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************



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
Function afGetKingakuDispKbn()
'************************************************************************
'*  関数名     : Function afGetKingakuDispKbn()
'*  機能概要   : 金額表示区分取得
'*  引数       : 無し
'*  戻り値     : True:成功、False:失敗
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'************************************************************************
Dim xSql				'Sql文字列
Dim xStrTemp()			'SQL戻り値
Dim xIntTemp	
Dim xResultCode

	afGetKingakuDispKbn = false
	
	'ｼﾞｰ、店舗ログインの場合、"1"を設定し、処理を抜ける
	If (apintFcKbn = "1") or (apintTenpoKbn = "0") Then
		apstrKingakuKbnDisp = 0
		apstrKingakuKbn = 1
		afGetKingakuDispKbn = true
		Exit Function
	End If

	'FC店舗(FC区分(店舗単価適用区分)＝1の店舗)の有無を判断する
	xSql = "SELECT " & _
		   "       店舗CD" & _
		   "  FROM M_店舗 WITH(NOLOCK)" & _
		   " WHERE 企業CD = " & apstrLogonKigyoCd & _
		   "   AND FC区分 = 1"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xIntTemp, xStrTemp, "afGetKingakuDispKbn(crw.asp)", apstrPGID, false)
    Select Case xResultCode
    Case SQL_SUCCESS
        apstrKingakuKbnDisp = 1
    Case SQL_DATA_NONE
	'検索データ無し
		apstrKingakuKbnDisp = 0
		If apintTenpoKbn = "0" Then
		    '店舗
		    apstrKingakuKbn = 1
		Else
		    '本部
		    apstrKingakuKbn = 0
		End If
    Case Else
        'SQL_NG
		aplngErrorCd = xResultCode
		Exit Function
    End Select

	afGetKingakuDispKbn = true

End Function
%>

<%
Function afGetFurikaeHyouji()
'************************************************************************
'*  関数名      : Function afGetFurikaeHyouji()
'*  機能概要    : 社内間振替金額項目のフラグを取得
'*  引数        : 無し
'*  戻り値　　  : True:成功 False:失敗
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
		    xSql = xSql & " WHERE 企業CD = " & apstrLogonKigyoCd
        Case 1
		'FCジー企業の場合
		    xSql = xSql & " WHERE 企業CD IN "
		    xSql = xSql & " (SELECT 表示企業CD "
		    xSql = xSql & " FROM MT_店舗選択表示_SEE WITH(NOLOCK) "
		    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & apstrLogonKigyoCd
		    xSql = xSql & " AND 表示切替日 >= '" & apstrKitenDate & "' "
		    xSql = xSql & " AND 表示店舗区分 =  0 "
		    xSql = xSql & " GROUP BY 表示企業CD )"
        Case 2
		'FCザー企業の場合
		    xSql = xSql & " WHERE 企業CD IN "
		    xSql = xSql & " (SELECT 表示企業CD "
		    xSql = xSql & " FROM MT_店舗選択表示_SOR WITH(NOLOCK) "
		    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & apstrLogonKigyoCd
		    xSql = xSql & " AND 表示切替日 >= '" & apstrKitenDate & "' "
		    xSql = xSql & " AND 表示店舗区分 =  0"
		    xSql = xSql & "  GROUP BY 表示企業CD ) "
        Case 3
		'SVR企業の場合
		    xSql = xSql & " WHERE 企業CD IN "
		    xSql = xSql & " (SELECT 表示企業CD "
		    xSql = xSql & " FROM MT_店舗選択表示_SVR WITH(NOLOCK) "
		    xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & apstrLogonKigyoCd
		    xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrLogonUserId & "' "
		    xSql = xSql & " AND 表示切替日 >= '" & apstrKitenDate & "' "
		    xSql = xSql & " AND 表示店舗区分 =  0 "
		    xSql = xSql & "  GROUP BY 表示企業CD ) "
		End Select

		'SQL実行
		Select Case cfGetSearchData(xSql, xstrTemp, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afGetFurikaeHyouji(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tfr030")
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



%>


<%
Sub asKensakuMakeHTML()
'************************************************************************
'*  関数名      : Sub asKensakuMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: Rev 13.4.23 新規作成 by 江崎
'*          　  : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.5.18  No.175 FC機能の強化  by 倉元
'************************************************************************
Dim xDate				'システム日付
Dim xTaisyo_Year
Dim xTaisyo_Month
Dim xTaisyo_Day
Dim xIndex

Dim xKigyoTitle
Dim xKigyoCode


	'システム日付を取得
	xDate = Left(cfSetDatetime(), 10)
	xTaisyo_Year = CLng(Left(xDate,4))
	xTaisyo_Month = CInt(Mid(xDate,6,2))
	xTaisyo_Day = CInt(Mid(xDate,9,2))
	
	'企業タイトル取得
	xKigyoTitle = ""
	xKigyoCode  = apstrLogonKigyoCd
	Select Case apstrPGID
		Case "TFR031","TFR032"
		'ｼﾞｰ・ｻﾞｰ
			If apstrPGID = "TFR031" Then
				xKigyoTitle = "企業名(R)"
			Else
				xKigyoTitle = "企業名(E)"
			End If
		Case "TFR033"
		'SVR
			xKigyoCode = 0
	End Select

%>

<!--HTML本文開始-->
<form name="frmKensaku" id="idFrmKensaku" action="../<%=apstrPGID%>/default.asp" target="_self"
      method="POST" onsubmit="return false">
      
<!--検索条件ヘッダ-->
<table width="100%">
<tr><td>
  <table width="770px" align="left" class="tbl_radius tbl_border">

	<!-- 対象年月日 -->
	<tr>
		<td width="200px" class="cell_header">対象年月日</td>
		<td width="570px" height="20px" class="cell_field">
			
			<% '管理者の場合はテキストボックス%>
			<% if Trim(CStr(Session("ComType"))) = 1 then %>
				<input type="text" class="txtNum4" id="Taisho_Year" name="Taisho_Year" value='<%=datepart("yyyy",xDate)%>' 
				maxlength="4">
			<%else%>
				<select size="1" id="idTaisho_Year" name="Taisho_Year" class="selNum4" onchange="afGetYoubi();">
				<%
				for xIndex = xTaisyo_Year - 2 to  xTaisyo_Year
					if xIndex = xTaisyo_Year then	'システム年か？%>
						<option value="<%=xIndex%>" selected><%=xIndex%></option>
					<%else%>
						<option value="<%=xIndex%>"><%=xIndex%></option><%
					end if
				next 
				%>
				</select>
			<%end if%>
			年
			<!--月-->
			<select size="1" id="idTaisho_Month" name="Taisho_Month" class="selNum2" onchange="afGetYoubi();">
			<%
			for xIndex = 1 to  12
				
				if xIndex = xTaisyo_Month then	'システム月か？%>
					<option value="<%= right("00" & xIndex,2)%>" selected><%=xIndex%></option>
				<%else%>
					<option value="<%=right("00" & xIndex,2)%>"><%=xIndex%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日-->
			<select size="1" id="idTaisho_Day" name="Taisho_Day" class="selNum2" onchange="afGetYoubi();">
			<%
			for xIndex = 1 to  31
				
				if xIndex = xTaisyo_Day then	'システム日か？%>
					<option value="<%= right("00" & xIndex,2)%>" selected><%=xIndex%></option>
				<%else%>
					<option value="<%=right("00" & xIndex,2)%>"><%=xIndex%></option><%
				end if
			next 
			%>
			</select>
			日
			<!-- カレンダー -->	
			<!--曜日-->
			<font id="idYoubi"></font>&nbsp;
			<!-- カレンダー -->
			<img id="idCalender1" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender" alt="カレンダーを表示します" 
				onclick="csSetCalender('idTaisho_Year', 'idTaisho_Month', 'idTaisho_Day', '対象年月日', '', afGetYoubi, '<%=xTaisyo_Year - 2%>', '<%=xTaisyo_Year%>', 200, 100);">
			<img id="idCalender2" src="<%=G_CON_IMG_CALENDER_DIS%>" class="imgCalender" style="display:none">
		</td>
		
	</tr>
	
	<!-- 企業名 -->
	<% If (apintFcKbn = 1) or (apintFcKbn = 2) then 'ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時 %>
	<tr>
		<!-- 企業名 -->
		<td class="cell_header"><% = xKigyoTitle %></td>
		<td class="cell_field">
			<select id="idKigyoSelector" name="selKigyoList" class="sel_100per"></select>
			<input type="hidden" id="idSelect_Kigyo_NoSelectLabelType"  name="Select_Kigyo_NoSelectLabelType" value ="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO) %>">
		</td>	
	</tr>
	<% ElseIf (apintFcKbn = 0) then %>
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="<%= apstrLogonKigyoCd %>">
	
	<% Else %>
		<input type="hidden" id="idKigyoSelector" name="selKigyoList" value="0">
	<% End If %>	

	<!-- 検索条件 -->
	<tr>
		<td class="cell_header">検索条件</td>
		<td class="cell_field">
			<label><input type="radio" name="rdoKensakuJoken" value="0">業態別</label>
			<label><input type="radio" name="rdoKensakuJoken" value="1">地区別</label>
		</td>
	</tr>
	
	<!-- 経費表示区分 -->
	<tr>
		<td class="cell_header">経費表示区分</td>
		<td class="cell_field">
			<label><input type="radio" name="rdoKeihiHyoujiKbn" value="0">予算</label>
			<label><input type="radio" name="rdoKeihiHyoujiKbn" value="1">実績</label>
		</td>
	</tr>

	<!-- 人件費表示区分 -->
	<tr>
		<td class="cell_header">人件費表示区分</td>
		<td class="cell_field">
			<label><input type="radio" name="rdoJinkenhiHyoujiKbn" value="0">勤怠</label>
			<label><input type="radio" name="rdoJinkenhiHyoujiKbn" value="1">経費</label>
		</td>
	</tr>
	
	<!-- 金額表示区分 -->
	<%If (apstrKingakuKbnDisp = "0") Then %>
		<input type="hidden" name="hidKingakuKbn" value="<%=apstrKingakuKbn%>">
		<input type="hidden" name="hidKingakuKbnDisp" value="<%=apstrKingakuKbnDisp%>">
	<%Else%>
		<tr>
			<td class="cell_header">金額表示区分</td>
			<td class="cell_field">
				<label><input type="radio" name="rdoKingakuKbn" onclick="asSetKingakuKbn(0)" value="0">本部仕入金額</label>
				<label><input type="radio" name="rdoKingakuKbn" onclick="asSetKingakuKbn(1)" value="1">店舗仕入金額</label>
			</td>
		</tr>
					
		<input type="hidden" name="hidKingakuKbn">
		<input type="hidden" name="hidKingakuKbnDisp" value="<%=apstrKingakuKbnDisp%>">
	<%End If%>
	
	<!-- 交通費 -->
	<tr>
		<td class="cell_header">交通費表示</td>
		<td class="cell_field">
			<label><input type="radio" name="rdoKoutuuhi" value="0">人件費に含む</label>
			<label><input type="radio" name="rdoKoutuuhi" value="1">表示しない</label>
		</td>
	</tr>

	<!-- カウント金額 -->
	<tr>
		<td class="cell_header">カウント金額</td>
		<td class="cell_field">
			<label><input type="radio" name="rdoCountMoney" value="0">人件費に含む</label>
			<label><input type="radio" name="rdoCountMoney" value="1">表示しない</label>
		</td>
	</tr>

    <!----- 社内間振替金額 ----->
		<%If (apintFurikaeHyojiKbn = 1) Then %>
			<tr>
				<td class="cell_header">社内間振替金額</td>
				<td class="cell_field">
					<label><input type="radio" name="rdoFurikae" onclick="asSetFurikaeKbn(0)" value="0">仕入に含む</label>
					<label><input type="radio" name="rdoFurikae" onclick="asSetFurikaeKbn(1)" value="1">表示しない</label>
				</td>
			</tr>
                <input type="hidden" name="hidFurikaeKbn">
		<%Else%>
				<input type="hidden" name="hidFurikaeKbn" value="-1">
		<%End If%>	

    <!-- 各比率計算対象 -->
    <tr>
        <td class="cell_header">各比率計算対象</td>
		<td class="cell_field">
			<label><input type="radio" name="rdoHiritsu" value="0">単日金額</label>
			<label><input type="radio" name="rdoHiritsu" value="1">累計金額</label>
		</td>
    </tr>

	</table>
</td></tr>
<tr><td>
	<table align="right">
		<tr>
			<td>		
			<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
			<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
			     onclick="frmKensaku.reset();asjOnLoad('0');" />
			</td>
		</tr>
	</table>	
</td></tr>
</table>

	
<!-- hidden -->
	<input type="hidden" name="hidSelTenpo"		value="<%=apstrLogonTenpoCd%>">
	<input type="hidden" name="hidFcKbn"        value="<%=apintFcKbn%>">
	<input type="hidden" name="hidBaseDate"     value="<%=apstrKitenDate%>">
	<input type="hidden" name="hidDay"          value="<%=xDate%>"> 
		
<!-- 各種ｾﾚｸﾄﾎﾞｯｸｽ用hidden項目-->
	<input type="hidden" id="idSelect_Common_Mode"         name="Select_Common_Mode"         value="<%= apintFcKbn%>">
	<input type="hidden" id="idSelect_Common_LogonKigyoCd" name="Select_Common_LogonKigyoCd" value="<%= apstrLogonKigyoCd%>">
	<input type="hidden" id="idSelect_Common_LogonUserId"  name="Select_Common_LogonUserId"  value="<%= apstrLogonUserId%>">
	<input type="hidden" id="idSelect_Common_TenpoKubun"   name="Select_Common_TenpoKubun"   value="<%= P_CON_TENPO%>">
	<input type="hidden" id="idSelect_Common_KitenDay"     name="Select_Common_KitenDay"     value="<%= apstrKitenDate%>">
	<input type="hidden" id="idSelect_Common_LogonTenpoCd" name="Select_Common_LogonTenpoCd" value="<%= apstrLogonTenpoCd%>">
	<input type="hidden" id="idSelect_Common_FormId"       name="Select_Common_FormId"        value="idFrmKensaku">

<!-- PDF帳票設定用 -->
	<input type="hidden" name="hidPage">
	<input type="hidden" name="hidDate">
	<input type="hidden" name="hidTime">
 </form>

<%
End Sub
%>

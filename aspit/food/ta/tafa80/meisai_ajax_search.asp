<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../tafa80/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'*              : Rev 14.2.24 総売/純売空入力可能対応 by tamura
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 19.8.22 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
	'■変数宣言
	Dim apintWStartDay			'週初曜日
	Dim apstrWStartDate			'週初日
	Dim apintKessanMonth		'決算月
	Dim apintKessanDay			'決算日
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGatsudoFlg			'月度ﾌﾗｸﾞ
	Dim apintBunseki			'分析金額(総売上、純売上の税込／税抜表示切替用)
	
	Dim xstrYear				'対象年
	Dim xstrMonth				'対象月
	Dim xstrKitenDay			'基点日
	Dim xintTenpoIdx			'店舗Index
	Dim xintTenpo				'店舗CD
	Dim xstrTenpo				'店舗名 
	
	Dim xintKensaku				'検索結果
    
    Dim xstrReducedTaxRateDate  '軽減税率開始日
    Dim xintExistReducedTaxRateFlg '軽減税率開始日以降あり:1 , なし:0
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xTempCnt					'検索結果件数
	Dim xIdx					
	
	call asMeisai_Search
	
Sub asMeisai_Search()	
	'POSTされた値を取得
	'JavaScriptのAjax呼出時に「afAjaxSearch_EscapeSJIS」で変換した項目はobjBASPを使用する必要があります
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName     = cfRequestToCStr("strLogName")
	apstrStartMode   = cfRequestToCStr("strStartMode")
	xintKensaku      = cfRequestToCInt("intKensaku", P_CON_MEISAI_KENSAKU_SUCCESS)
	apintWStartDay   = cfRequestToCInt("intWStartDay", 1)
	apstrWStartDate  = cfRequestToCStr("strWStartDate")
	apintKessanMonth = cfRequestToCInt("intKessanMonth", 3)
	apintKessanDay   = cfRequestToCInt("intKessanDay", 99)
	apintNendoFlg    = cfRequestToCInt("intNendoFlg", 0)
	apintGatsudoFlg  = cfRequestToCInt("intGatsudoFlg", 0)
	xstrYear         = cfRequestToCStr("strTaisyoYear")
	xstrMonth        = cfRequestToCStr("strTaisyoMonth")
	xstrKitenDay     = cfRequestToCStr("strKitenDay")
	xintTenpoIdx     = cfRequestToCInt("intTenpo", 0)
	xstrTenpo		 = cfRequestToCStrWithBASP("strTaisyoTenpo", objBASP)
	apintBunseki     = cfRequestToCInt("intBunseki", 3)
	Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' 入力年月が登録可能かチェック
	'--------------------------------------------------
	If Not cfIsRegistableJissekiTable("A_日別売上F", xstrYear&"/"&xstrMonth, Trim(Session("wk_ComCd")), False) Then
		
		'--------------------------------------------------
		' DB接続解除
		'--------------------------------------------------
		Call cfCloseDatabase
		
		'--------------------------------------------------------
		' 返却データ作成
		'--------------------------------------------------------
		Response.Clear()
		'指定期間(日付)のデータは入力できません
		Response.Write("disabled")
				
	Else
	    '--------------------------------------------------
		' 店舗CDの取得
		'--------------------------------------------------
		If Trim(Session("wk_ComType")) = CON_HONBU Then		
		    If Not afGetTenpoCd() Then
		        Call cfCloseDatabase
		        Response.Clear()
		        'エラー発生
		        Response.Write("err")
		        Exit Sub
		    End If
		Else
		    xintTenpo =  Trim(Session("wk_BrcCd"))
		End If
		    
        '--------------------------------------------------
		' 軽減税率開始日の取得
		'--------------------------------------------------
        Call afGetReducedTaxRateDate()
	    
		'--------------------------------------------------
		' メイン処理
		'--------------------------------------------------
		Call asMeisai_Search_ajaxMain()
	
        '--------------------------------------------------
		' 軽減税率開始日以降の存在フラグをセット
		'--------------------------------------------------
        Call asSetExistReducedTaxRateFlg()

		'--------------------------------------------------
		' DB接続解除
		'--------------------------------------------------
		Call cfCloseDatabase
	
	
		'--------------------------------------------------------
		' 返却データ作成
		'--------------------------------------------------------
		Response.Clear()
		Select Case xintKensaku
		Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
			Response.Write("err")
		Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
			Response.Write("data_none")
		Case P_CON_MEISAI_KENSAKU_SUCCESS	'検索成功
			Call asCreateHtml_Meisai_Search()
		End Select
	
	End If
End Sub

Sub asMeisai_Search_ajaxMain()
	'--------------------------------------------------------
	' データ取得処理を実行
	'--------------------------------------------------------
On Error Resume Next
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "       Z.年月日 AS 売上日 "
	xSql = xSql & "     , Z.年月日 + '(' + CASE DATEPART(WEEKDAY, Z.年月日) "
	xSql = xSql & "         WHEN 1 THEN '日' "
	xSql = xSql & "         WHEN 2 THEN '月' "
	xSql = xSql & "         WHEN 3 THEN '火' "
	xSql = xSql & "         WHEN 4 THEN '水' "
	xSql = xSql & "         WHEN 5 THEN '木' "
	xSql = xSql & "         WHEN 6 THEN '金' "
	xSql = xSql & "         WHEN 7 THEN '土' "
	xSql = xSql & "         END + ')' AS 売上日表示用 "
	xSql = xSql & "     , DBO.FN_GETWEEKCD(Z.年月日, ?, ?, ?, ?, ?, ?) AS 週CD "
				Call xParameterList.AddNumeric(apintWStartDay, 1, 0)	'週初曜日…Numeric(1, 0)
				Call xParameterList.AddVarchar(apstrWStartDate, 5)	'週初日…Varchar(5)
				Call xParameterList.AddNumeric(apintKessanMonth, 2, 0)	'決算月…Numeric(2, 0)
				Call xParameterList.AddNumeric(apintKessanDay, 2, 0)	'決算日…Numeric(2, 0)
				Call xParameterList.AddNumeric(apintNendoFlg, 1, 0)	'年度ﾌﾗｸﾞ…Numeric(1, 0)
				Call xParameterList.AddNumeric(apintGatsudoFlg, 1, 0)	'月度ﾌﾗｸﾞ…Numeric(1, 0)
				
	xSql = xSql & "     , DBO.FN_GETNENDO(Left(Z.年月日,7), ?, ?, ?, ?) AS 年度 "			
				Call xParameterList.AddNumeric(apintKessanMonth, 2, 0)	'決算月…Numeric(2, 0)
				Call xParameterList.AddNumeric(apintKessanDay, 2, 0)	'決算日…Numeric(2, 0)
				Call xParameterList.AddNumeric(apintNendoFlg, 1, 0)	'年度ﾌﾗｸﾞ…Numeric(1, 0)
				Call xParameterList.AddNumeric(apintGatsudoFlg, 1, 0)	'月度ﾌﾗｸﾞ…Numeric(1, 0)
	xSql = xSql & "     , DATEPART(WEEKDAY, Z.年月日) AS 曜日区分 "
	xSql = xSql & "     , CASE "
	xSql = xSql & "         WHEN M.年月日 IS NULL "
	xSql = xSql & "         THEN CASE DATEPART(WEEKDAY, Z.年月日) "
	xSql = xSql & "             WHEN 1 THEN 2 "
	xSql = xSql & "             WHEN 7 THEN 1 "
	xSql = xSql & "             ELSE 0 "
	xSql = xSql & "             END "
	xSql = xSql & "         ELSE 2 "
	xSql = xSql & "         END AS 休日区分 "
    If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then '税込表示時は売上を計算して表示
	    xSql = xSql & "     , (CASE WHEN TMP_日別売上.総売上 IS NULL THEN NULL ELSE ISNULL(TMP_日別売上.総売上, 0)+ISNULL(TMP_日別売上.消費税, 0) END) AS 総売上 "
	    xSql = xSql & "     , (CASE WHEN TMP_日別売上.純売上 IS NULL THEN NULL ELSE ISNULL(TMP_日別売上.純売上, 0)+ISNULL(TMP_日別売上.消費税, 0) END) AS 純売上 "
	Else
	    xSql = xSql & "     , TMP_日別売上.総売上 AS 総売上 "
	    xSql = xSql & "     , TMP_日別売上.純売上 AS 純売上 "
	End If
	xSql = xSql & "     , ISNULL(TMP_日別売上.消費税, 0) AS 消費税 "
	xSql = xSql & "     , ISNULL(TMP_日別売上.組数, 0)   AS 組数 "
	xSql = xSql & "     , ISNULL(TMP_日別売上.客数, 0)   AS 客数 "
	xSql = xSql & "     , DBO.FN_GETSHOUHIZEIRITU(Z.年月日) AS 消費税率 "
	If apstrwkComType = CON_HONBU Then
	'本部ログイン時（入力制御は行わない）
		xSql = xSql & "     , 0                                 AS 入力制御フラグ "
	Else
	
		xSql = xSql & "     , ( "
		xSql = xSql & "         SELECT "
		xSql = xSql & "               CASE MK.入力制御区分 "
		xSql = xSql & "                 WHEN 0 THEN 0 "
		xSql = xSql & "                 ELSE CASE "
		xSql = xSql & "                     WHEN DATEADD(DAY, MK.入力制御日数, CONVERT(VARCHAR, Z.年月日, 111)) + ' ' + ISNULL(MK.入力可能時刻, '00:00') < GETDATE() "
		xSql = xSql & "                     THEN 1 "
		xSql = xSql & "                     ELSE 0 "
		xSql = xSql & "                     END "
		xSql = xSql & "                 END "
		xSql = xSql & "         FROM "
		xSql = xSql & "             M_企業修正 AS MK WITH (NOLOCK) "
		xSql = xSql & "         WHERE "
		xSql = xSql & "             MK.企業CD = ? "
					Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		xSql = xSql & "     )                                   AS 入力制御フラグ "
	End If

	xSql = xSql & "     , ISNULL(TMP_日別売上.消費税_標準税率分, 0)   AS 消費税_標準税率分 "
	xSql = xSql & "     , ISNULL(TMP_日別売上.消費税_軽減税率分, 0)   AS 消費税_軽減税率分 "

	xSql = xSql & " FROM "
	xSql = xSql & "     Z_年月日 AS Z WITH (NOLOCK) "
	xSql = xSql & "     LEFT JOIN ( "
	xSql = xSql & "         SELECT "
	xSql = xSql & "               開始日 "
	xSql = xSql & "             , 終了日 "
	xSql = xSql & "         FROM "
	xSql = xSql & "             FN_GETGETSUDOHANNI(?, ?, ?) "
				Call xParameterList.AddVarchar((xstrYear& "/" &xstrMonth), 7)	'対象年月月…Varchar(7)
				Call xParameterList.AddNumeric(apintKessanDay, 2, 0)	'決算日…Numeric(2, 0)
				Call xParameterList.AddNumeric(apintGatsudoFlg, 1, 0)	'月度ﾌﾗｸﾞ…Numeric(1, 0)
	xSql = xSql & "     ) AS F "
	xSql = xSql & "         ON Z.年月日 BETWEEN F.開始日 AND 終了日 "
	xSql = xSql & "     LEFT JOIN M_祝祭日 AS M WITH (NOLOCK) "
	xSql = xSql & "         ON M.年月日 = Z.年月日 "
	xSql = xSql & "     LEFT JOIN ( "
	xSql = xSql & "         SELECT "
	xSql = xSql & "               A.売上日 "
	xSql = xSql & "             , A.総売上 "
	xSql = xSql & "             , A.純売上 "
	xSql = xSql & "             , A.消費税 "
	xSql = xSql & "             , A.組数 "
	xSql = xSql & "             , A.客数 "
	xSql = xSql & "             , A.消費税_標準税率分 "
	xSql = xSql & "             , A.消費税_軽減税率分 "
	xSql = xSql & "         FROM "
	xSql = xSql & "             A_日別売上F AS A WITH (NOLOCK) "
	xSql = xSql & "         WHERE "
	xSql = xSql & "             A.企業CD = ? "
				Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
	xSql = xSql & "             AND A.店舗CD = ? "
			If apstrwkComType = CON_HONBU Then
			'本部ログイン時
				Call xParameterList.AddNumeric(xintTenpo, 4, 0)	'店舗CD…Numeric(4, 0)
			ElseIf apstrwkComType = CON_TENPO Then
			'店舗ログイン時
				Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
			End If
	xSql = xSql & "     ) AS TMP_日別売上 "
	xSql = xSql & "         ON TMP_日別売上.売上日 = Z.年月日 "
	xSql = xSql & " WHERE "
	xSql = xSql & "     Z.年月日 BETWEEN F.開始日 AND 終了日 "
	xSql = xSql & " ORDER BY "
	xSql = xSql & "     Z.年月日"


	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTemp, "asMeisai_Search_ajaxMain(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asMeisai_Search_ajaxMain(meisai_ajax_search.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrLogName)
		xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
	Case SQL_DATA_NONE
		xintKensaku = P_CON_MEISAI_KENSAKU_NONE
	Case Else
		'SQL_SUCCESS
		xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
	End Select

	Set xParameterList = Nothing

On Error GoTo 0

End Sub
	
Sub asCreateHtml_Meisai_Search()
Dim xSouuriLabel
Dim xJunuriValue
Dim xJunuriLabel

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<form action="default.asp" method="POST" name="frmMeisai" onsubmit="return false" target="_self">	<%'フォームの設定%>
<br>
<%'検索条件ラベルdiv%>
<div class="divKensakuJyoken" style="width:660px;">
		<table>
			<tr>
				<td nowrap class="cell_left">対象年月&nbsp;&nbsp;&nbsp;：</td>
				<td nowrap class="cell_left" style="padding-left:5px;">
				<span  id="idTaisyoYear"><%=xstrYear%> </span>年&nbsp
				<span  id="idTaisyoMonth"><%=xstrMonth%> </span>月度&nbsp</td>
	<%	If apstrwkComType = CON_HONBU Then%>
				<td nowrap class="cell_left" style="padding-left:35px;">&nbsp;店舗名&nbsp;&nbsp;&nbsp;：&nbsp</td>
				<td nowrap class="cell_left" style="padding-left:5px;">
				<span id="idTaisyoTenpo"><%=xstrTenpo%></span></td>
	<%	End If%>
			</tr>
		</table>
</div>

<br>
<%'日別売上明細テーブル%>
<table class="tbl_radius tbl_shadow tbl_border">
<colgroup>
	<col width="100px">
	<col width="120px">
	<col width="120px">
	<col width="120px">
    <% If xintExistReducedTaxRateFlg Then %>
	    <col width="120px">
	    <col width="120px">
    <% End If %>
	<col width="100px">
	<col width="100px">
</colgroup>

<% If xintExistReducedTaxRateFlg Then %>
<%'軽減税率開始日以降あり%>
    <tr>
	    <td rowspan="2" class="cell_header cell_center">
		    売上日
	    </td>
	    <%If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then %>
		    <td rowspan="2" class="cell_header cell_center">
			    総売上（税込）
		    </td>
	    <% Else %>
		    <td rowspan="2" class="cell_header cell_center">
			    総売上（税抜）
		    </td>
	    <%End if%>
	    <%If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then %>
		    <td rowspan="2" class="cell_header cell_center">
			    純売上（税込）
		    </td>
	    <% Else%>
		    <td rowspan="2" class="cell_header cell_center">
			    純売上（税抜）
		    </td>
	    <%End if%>
	    <td colspan="3" class="cell_header cell_center">
		    消費税
	    </td>
	    <td rowspan="2" class="cell_header cell_center">
		    組数
	    </td>
	    <td rowspan="2" class="cell_header cell_center">
		    客数
	    </td>
    </tr>
    <tr>
        <td class="cell_header cell_center">
            標準税率分
        </td>
        <td class="cell_header cell_center">
            軽減税率分
        </td>
        <td class="cell_header cell_center">
            合計
        </td>
    </tr>
<% Else %>
<%'軽減税率開始日以降なし%>
    <tr>
	    <td class="cell_header cell_center">
		    売上日
	    </td>
	    <%If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then %>
	        <td class="cell_header cell_center">
			    総売上（税込）
		    </td>
	    <% Else %>
	        <td class="cell_header cell_center">
			    総売上（税抜）
		    </td>
	    <%End if%>
	    <%If apintBunseki = P_CON_BUNSEKI_SOUURI_ZEIKOMI or apintBunseki = P_CON_BUNSEKI_JUNURI_ZEIKOMI then %>
	        <td class="cell_header cell_center">
			    純売上（税込）
		    </td>
	    <% Else%>
	        <td class="cell_header cell_center">
			    純売上（税抜）
		    </td>
	    <%End if%>
	    <td class="cell_header cell_center">
		    消費税
	    </td>
	    <td class="cell_header cell_center">
		    組数
	    </td>
	    <td class="cell_header cell_center">
		    客数
	    </td>
    </tr>
<% End If %>
<% For xIdx = 0 To xTempCnt-1 %>
	<%
	if isnull(xTemp(6,xIdx)) then
		xSouuriLabel = ""
	else
		xSouuriLabel = FormatNumber(xTemp(6,xIdx),0,-1,0,-1)
	end if
	if isnull(xTemp(7,xIdx)) then
		xJunuriValue = ""
		xJunuriLabel = ""
	else
		xJunuriValue = xTemp(7,xIdx)
		xJunuriLabel = FormatNumber(xTemp(7,xIdx),0,-1,0,-1)
	end if
	%>
	<tr>
		<%'売上日%>
		<%If xTemp(5,xIdx) = P_CON_DAY_SATURDAY then %>
			<td nowrap class ="cell_field colorWeekdaySecond_7 cell_left">
				<%=xTemp(1,xIdx)%>
			</td>
		<%ElseIf xTemp(5,xIdx) = P_CON_DAY_HOLIDAY then %>
			<td nowrap class ="cell_field colorHolidaySecond cell_left">
				<%=xTemp(1,xIdx)%>
			</td>
		<%Else %>
			<td nowrap class ="cell_field  cell_left">
				<%=xTemp(1,xIdx)%>
			</td>
		<%End If%>
		<%'総売上%>
		<td class ="cell_field  cell_right">
		<%If xTemp(12,xIdx) = P_CON_INPUT_CONTROL_ON or Datediff("d",left(now,10),xTemp(0,xIdx)) > 0 then %>
			<span id = "idSouUriage<%=xIdx%>" name = "SouUriage<%=xIdx%>" class ="txtNum11 SouUriage" maxlength = "11"><%=xSouuriLabel%></span>&nbsp;円
		<%Else%>
			<input type ="text" id = "idSouUriage<%=xIdx%>" name = "SouUriage<%=xIdx%>" class ="txtNum11 SouUriage CanmaFormat" onkeydown="if(event.keyCode==13){event.keyCode=9};" maxlength = "11" value="<%=xSouuriLabel%>">&nbsp;&nbsp;円
		<%End If%>
		</td>
		<%'純売上%>
		<td class="cell_field cell_right">
			<span id = "idJunUriage<%=xIdx%>" name = "JunUriage<%=xIdx%>" class ="txtNum11 " maxlength = "11"><%=xJunuriLabel%></span>&nbsp;円
			<input type ="hidden" id = "idHidJunUriage<%=xIdx%>" name = "HidJunUriage<%=xIdx%>" class ="txtNum11 CanmaFormat" maxlength = "11" value ="<%=xJunuriValue%>">
		</td>
        <% If xintExistReducedTaxRateFlg Then %>
            <%'標準税率分%>
		    <td class="cell_field cell_right">
		    <%If Datediff("d",xstrReducedTaxRateDate,xTemp(0,xIdx)) > -1 then %>
		        <%If xTemp(12,xIdx) = P_CON_INPUT_CONTROL_ON or Datediff("d",left(now,10),xTemp(0,xIdx)) > 0 then %>
			        <span id = "idStandardTaxRate_<%=xIdx%>" name = "StandardTaxRate<%=xIdx%>" class ="txtNum11 InputColum" maxlength = "11"><%=FormatNumber(xTemp(13,xIdx),0,-1,0,-1)%></span>&nbsp;円
		        <%Else%>
			        <input type ="text" id = "idStandardTaxRate_<%=xIdx%>" name = "StandardTaxRate<%=xIdx%>" class ="txtNum11 ReducedTaxRate InputColum CanmaFormat" onkeydown="if(event.keyCode==13){event.keyCode=9};" maxlength = "11" value="<%=FormatNumber(xTemp(13,xIdx),0,-1,0,-1)%>">&nbsp;&nbsp;円
		        <%End If%>
            <%End If%>
		    </td>
            <%'軽減税率分%>
		    <td class="cell_field cell_right">
		    <%If Datediff("d",xstrReducedTaxRateDate,xTemp(0,xIdx)) > -1 then %>
		        <%If xTemp(12,xIdx) = P_CON_INPUT_CONTROL_ON or Datediff("d",left(now,10),xTemp(0,xIdx)) > 0 or Datediff("d",xTemp(0,xIdx),xstrReducedTaxRateDate) > 0 then %>
			        <span id = "idReducedTaxRate_<%=xIdx%>" name = "ReducedTaxRate<%=xIdx%>" class ="txtNum11 InputColum" maxlength = "11"><%=FormatNumber(xTemp(14,xIdx),0,-1,0,-1)%></span>&nbsp;円
		        <%Else%>
			        <input type ="text" id = "idReducedTaxRate_<%=xIdx%>" name = "ReducedTaxRate<%=xIdx%>" class ="txtNum11 ReducedTaxRate InputColum CanmaFormat" onkeydown="if(event.keyCode==13){event.keyCode=9};" maxlength = "11" value="<%=FormatNumber(xTemp(14,xIdx),0,-1,0,-1)%>">&nbsp;&nbsp;円
		        <%End If%>
            <%End If%>
		    </td>
        <% End If %>
		<%'合計(消費税)%>
		<td class="cell_field cell_right">
		<%If xTemp(12,xIdx) = P_CON_INPUT_CONTROL_ON or Datediff("d",left(now,10),xTemp(0,xIdx)) > 0 or Datediff("d",xstrReducedTaxRateDate,xTemp(0,xIdx)) > -1 then %>
			<span id = "idSyouhizei<%=xIdx%>" name = "Syouhizei<%=xIdx%>" class ="txtNum11 InputColum" maxlength = "11"><%=FormatNumber(xTemp(8,xIdx),0,-1,0,-1)%></span>&nbsp;円
		<%Else%>
			<input type ="text" id = "idSyouhizei<%=xIdx%>" name = "Syouhizei<%=xIdx%>" class ="txtNum11 Syouhizei InputColum CanmaFormat" onkeydown="if(event.keyCode==13){event.keyCode=9};" maxlength = "11" value="<%=FormatNumber(xTemp(8,xIdx),0,-1,0,-1)%>">&nbsp;&nbsp;円
		<%End If%>
		<input type="hidden" id = "idHidSyouhizei<%=xIdx%>" name = "HidSyouhizei<%=xIdx%>" class ="txtNum11 CanmaFormat" maxlength = "11" value ="<%=xTemp(8,xIdx)%>">
		</td>
		<%'組数%>
		<td class="cell_field cell_right">
		<%If xTemp(12,xIdx) = P_CON_INPUT_CONTROL_ON or Datediff("d",left(now,10),xTemp(0,xIdx)) > 0 then %>
			<span id = "idGroupNumb<%=xIdx%>" name = "GroupNumb<%=xIdx%>" class ="txtNum7 InputColum" maxlength = "7"><%=FormatNumber(xTemp(9,xIdx),0,-1,0,-1)%></span>&nbsp;組
		<%Else%>
			<input type ="text" id = "idGroupNumb<%=xIdx%>" name = "GroupNumb<%=xIdx%>" class ="txtNum7 GroupNumb InputColum CanmaFormat" onkeydown="if(event.keyCode==13){event.keyCode=9};" maxlength = "7" value="<%=FormatNumber(xTemp(9,xIdx),0,-1,0,-1)%>">&nbsp;&nbsp;組			
		<%End If%>
		</td>
		<%'客数%>
		<td class="cell_field cell_right">
		<%If xTemp(12,xIdx) = P_CON_INPUT_CONTROL_ON or Datediff("d",left(now,10),xTemp(0,xIdx)) > 0 then %>
			<span id = "idKyakuNumb<%=xIdx%>" name = "KyakuNumb<%=xIdx%>" class ="txtNum7 InputColum" maxlength = "7"><%=FormatNumber(xTemp(10,xIdx),0,-1,0,-1)%></span>&nbsp;名
		<%Else%>
			<input type ="text" id = "idKyakuNumb<%=xIdx%>" name = "KyakuNumb<%=xIdx%>" class ="txtNum7 KyakuNumb InputColum CanmaFormat" onkeydown="if(event.keyCode==13){event.keyCode=9};" maxlength = "7" value="<%=FormatNumber(xTemp(10,xIdx),0,-1,0,-1)%>">&nbsp;&nbsp;名
		<%End If%>
		</td>
		
		<input type="hidden" id = "idUriagebi<%=xIdx%>" name ="Uriagebi<%=xIdx%>" value="<%=xTemp(0,xIdx)%>">	<!--売上日-->
		<input type="hidden" id = "idWeekCd<%=xIdx%>" name ="WeekCd<%=xIdx%>" value="<%=xTemp(2,xIdx)%>">	<!--週CD-->
		<input type="hidden" id = "idYoubiKbn<%=xIdx%>" name ="YoubiKbn<%=xIdx%>" value="<%=xTemp(4,xIdx)%>">	<!--曜日区分-->
		<input type="hidden" id = "idHolidayKbn<%=xIdx%>" name ="HolidayKbn<%=xIdx%>" value="<%=xTemp(5,xIdx)%>">	<!--休日区分-->
		<input type="hidden" id = "idTaxRate<%=xIdx%>" name ="TaxRate<%=xIdx%>" value="<%=xTemp(11,xIdx)%>">	<!--消費税率-->
		<input type="hidden" id = "idChgFlg<%=xIdx%>"name ="ChgFlg<%=xIdx%>"  value="0">	<!--変更フラグを0:Falseにセット-->
		<input type="hidden" id = "idHidStandardTaxRate<%=xIdx%>" name = "HidStandardTaxRate<%=xIdx%>" class ="txtNum11 CanmaFormat" maxlength = "11" value ="<%=xTemp(13,xIdx)%>"> <!--更新用標準税率分-->
		<input type="hidden" id = "idHidReducedTaxRate<%=xIdx%>" name = "HidReducedTaxRate<%=xIdx%>" class ="txtNum11 CanmaFormat" maxlength = "11" value ="<%=xTemp(14,xIdx)%>">   <!--更新用軽減税率分-->
		<input type="hidden" id = "idReducedTaxRateFlg<%=xIdx%>"name ="ReducedTaxRateFlg<%=xIdx%>"  value="<%=afGetReducedTaxRateFlg(xTemp(0,xIdx))%>">	<!--軽減税率開始フラグ-->

	</tr>
<% Next %>

</table>
		<input type="hidden" id="hidShoriMode" name="hidShoriMode" value="1">					<!--処理モード-->
		<input type="hidden" id="hidStartMode_2" name="hidStartMode_2" value="<%=apstrStartMode%>">	<!--StartMode-->
		<input type="hidden" id="hidTaisyoYM" name="hidTaisyoYM" value="<%=xstrYear & "/" & xstrMonth%>">		<!--検索条件部・対象年月-->
		<input type="hidden" id="hidKitenDay" name="hidKitenDay" value="<%=xstrKitenDay%>">						<!--検索条件部・基点日-->
		<input type="hidden" id="hidTenpoCD" name="hidTenpoCD" value="<%=xintTenpo%>">		<!--店舗コード-->
		<input type="hidden" id="hidTenpoIdx" name="hidTenpoIdx" value="<%=xintTenpoIdx%>">		<!--店舗Index-->
		<input type="hidden" id="hidEndofMonth" name="hidEndofMonth" value="<%=xTempCnt%>">	<!--月末日-->
		<input type="hidden" id="hidNendo" name="hidNendo" value="<%=xTemp(3,0)%>">				<!--年度-->
		<input type="hidden" id="hidBunseki" name="hidBunseki" value="<%=apintBunseki%>">		<!--分析金額-->
		
</form>
<%
End Sub

Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗CDを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.8.5 新規作成 by 森川
'************************************************************************
Dim xstrSql
Dim xCnt
Dim xData()
Dim xParameterList

	afGetTenpoCd = False
	
	Set xParameterList = New ParameterList

	xstrSql = ""
	xstrSql = xstrSql & "SELECT 表示店舗CD "
	xstrSql = xstrSql & "  FROM MT_店舗選択表示"
	xstrSql = xstrSql & " WHERE ﾛｸﾞｵﾝ企業CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	xstrSql = xstrSql & "   AND 表示店舗区分 = " & G_CON_TENPO_KBN_TENPO
	xstrSql = xstrSql & "   AND 表示企業CD = ? "
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd,8,0)	'企業CD…Numeric(8, 0)
	xstrSql = xstrSql & "   AND 表示順 IN (?)"
	    Call xParameterList.AddNumeric(xintTenpoIdx,3,0)	'店舗Index…Numeric(3, 0)
	xstrSql = xstrSql & "   AND 表示切替日 >= ? "
	     Call xParameterList.AddVarchar(xstrKitenDay,10)	'基点日…Varchar(10)

	'店舗CDデータ取得
	Select Case cfMkArraySearchData_Param(xstrSql,xParameterList, xCnt, xData, "afGetTenpoCd(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
		'エラー
            Call csOutputLogTxt(err.number,"afGetTenpoCd(meisai_ajax_search.asp):" & err.Description & "【SQL】" & xstrSql, "Error", apstrLogName)
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		    Set xParameterList = Nothing
			Exit Function
		Case SQL_SUCCESS
			xintTenpo     = xData(0,0)
	End Select

    Set xParameterList = Nothing

	afGetTenpoCd = True

End Function
    
Function afGetReducedTaxRateDate()
'************************************************************************
'*  関数名　　　: Function afGetReducedTaxRateDate()
'*  機能概要　　: 軽減税率開始日を取得する
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 19.8.22 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
Dim xSql
Dim xResultCode

	afGetReducedTaxRateDate = False

	xSql = " SELECT 軽減税率開始日 FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE ID = 1"

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xstrReducedTaxRateDate, "afGetReducedTaxRateDate(meisai_vbs.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		'検索データ無し
		Exit Function
    Case Else
        'SQL_NG
		Exit Function
    End Select

	afGetReducedTaxRateDate = True

End Function

Function afGetReducedTaxRateFlg(Uriagebi)
'************************************************************************
'*  関数名　　　: afSetReducedTaxRateFlg(Uriagebi)
'*  機能概要　　: 軽減税率開始フラグを取得する
'*  引数　　　　: 売上日
'*  戻り値　　　: 1:軽減税率開始以降 / 0:軽減税率開始前
'*  備考　　　　: 
'*  更新履歴　　: Rev 19.8.22 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************

    If Uriagebi < xstrReducedTaxRateDate Then
	    afGetReducedTaxRateFlg = 0
    Else
	    afGetReducedTaxRateFlg = 1
    End If

End Function

Sub asSetExistReducedTaxRateFlg()
'************************************************************************
'*  関数名　　　: Sub asSetExistReducedTaxRateFlg()
'*  機能概要　　: 軽減税率開始日以降の存在フラグをセットする
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 19.8.22 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************

    If xTemp(1,xTempCnt-1) < xstrReducedTaxRateDate Then
	    xintExistReducedTaxRateFlg = 0
    Else
	    xintExistReducedTaxRateFlg = 1
    End If

End Sub

%>

<%@ Language=VBScript %>
<% Option Explicit %>
<!-- tenpocheck.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../tbf050/message.asp"-->

<%
'************************************************************************
'*  ファイル名　　: tenpocheck.asp
'*  機能概要　　　: 店舗確認画面を表示
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                : Rev 15.10.7  店舗確認更新後にエラーとなりメッセージが表示されない不具合対応 by 高木
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Const P_CON_TITLE = "店舗確認"
Const P_CON_ERROR_NOT_RETRY = 98
Const P_CON_ERROR_RETRY = 99

Dim apShoriMode			'処理ﾓｰﾄﾞ(0:初期表示 1:更新)
Dim apKigyoCd           '企業CD
Dim apTenpoCd           '店舗CD
Dim apTaisyoFlg         '対象ﾌﾗｸﾞ(0:従業員/店舗 1:社員 2:PA)
Dim apGetudo            '対象月度
Dim apKakuninDataTbl()  '店舗確認ﾃﾞｰﾀ
Dim apKakuninDataCnt    '店舗確認ﾃﾞｰﾀ数
Dim apintMsgCd          'ﾒｯｾｰｼﾞCD
Dim apstrDate

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
	
	'ﾒｲﾝ処理
	Call asMain

Sub asMain()
'************************************************************************
'*  関数名　　　  : Sub asMain()
'*  機能概要　　  : ﾒｲﾝ処理
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'************************************************************************
		
	'POSTされた値を取得
	apShoriMode		= Trim(CStr(Request("ShoriMode")))
	apKigyoCd		= Trim(CStr(Request("KigyoCd")))
	apTenpoCd		= Trim(CStr(Request("TenpoCd")))
	apTaisyoFlg  	= Trim(CStr(Request("TaisyoFlg")))
	apGetudo  	    = Trim(CStr(Request("Getudo")))
	
	If apShoriMode = "1" Then
	    Call csCollectOperationLog("確認実行")
		'DB接続
		If Not(cfConnectDatabase) Then
			apintMsgCd = 99
			Call asSub_Kakuni_MessageHtml(P_CON_TITLE,apintMsgCd)
			Exit Sub
		End If
		
		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
		objConn.BeginTrans
		
		'店舗確認更新処理
		If Not afUpdateTenpoCheck Then
			Call asSub_Kakuni_MessageHtml(P_CON_TITLE,apintMsgCd)
			Exit Sub
		End If
		
		'ｺﾐｯﾄ
		objConn.CommitTrans
		Call cfCloseDatabase
		
		'結果表示
		apintMsgCd = 11
		Call asSub_Kakuni_MessageHtml(P_CON_TITLE,apintMsgCd)
	
	Else
		Call csCollectOperationLog("店舗確認画面表示")
		'勤怠確認ﾃﾞｰﾀ取得
		If Not afGetKakuninData Then
			Call asSub_Kakuni_MessageHtml(P_CON_TITLE,apintMsgCd)
			Exit Sub
		End If
		
		'検索結果表示
		Call asMakeHtml()
		
	End If

End Sub

Function afUpdateTenpoCheck()
'************************************************************************
'*  関数名　　　  : Function afUpdateTenpoCheck()
'*  機能概要　　  : 店舗確認処理
'*	引数		  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

	afUpdateTenpoCheck = False
	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " 	企業CD "
	xSql = xSql & " FROM B_勤怠確認F WITH(NOLOCK)"
	xSql = xSql & " WHERE "
	xSql = xSql & " 	企業CD = " & apKigyoCd
	xSql = xSql & " AND 店舗CD = " & apTenpoCd
	
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateTenpoCheck(tenpocheck.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select

	'**登録処理**
	If xCnt = 0 Then
		
		xSql = ""
		xSql = xSql & " INSERT INTO B_勤怠確認F "
		xSql = xSql & " (   企業CD, "
		xSql = xSql & "     店舗CD, "
		xSql = xSql & "     月度, "
		xSql = xSql & "     月度PA, "
		xSql = xSql & "     確認日時, "
		xSql = xSql & "     確認ﾕｰｻﾞID, "
		xSql = xSql & "     確認日時PA, "
		xSql = xSql & "     確認ﾕｰｻﾞIDPA )"
		xSql = xSql & " VALUES "
		xSql = xSql & " (   " & apKigyoCd & ","
		xSql = xSql & "     " & apTenpoCd & ","
		'従業員・店舗の場合
		If apTaisyoFlg = "0" Then
		xSql = xSql & "     '" & apGetudo & "',"
		xSql = xSql & "     '" & apGetudo & "',"
		xSql = xSql & "     '" & cfSetDatetime() & "',"
		xSql = xSql & "     '" & Session("LOGONID") & "', "
		xSql = xSql & "     '" & cfSetDatetime() & "',"
		xSql = xSql & "     '" & Session("LOGONID") & "' "
		End If
		'社員の場合
		If apTaisyoFlg = "1" Then
		xSql = xSql & "     '" & apGetudo & "',"
		xSql = xSql & "     '',"
		xSql = xSql & "     '" & cfSetDatetime() & "',"
		xSql = xSql & "     '" & Session("LOGONID") & "',"
		xSql = xSql & "     '',''"
		End If
		'PAの場合
		If apTaisyoFlg = "2" Then
		xSql = xSql & "     '',"
		xSql = xSql & "     '" & apGetudo & "',"
		xSql = xSql & "     '','',"	
		xSql = xSql & "     '" & cfSetDatetime() & "',"
		xSql = xSql & "     '" & Session("LOGONID") & "'"
		End If
		xSql = xSql & "  )"
	
	'**更新処理**
	Else
		
		xSql = ""
		xSql = xSql & " UPDATE B_勤怠確認F "
		xSql = xSql & "    SET "
		'従業員・店舗の場合
		If apTaisyoFlg = "0" Then
		xSql = xSql & "        月度 = '" & apGetudo & "', "
		xSql = xSql & "        確認日時 = '" & cfSetDatetime() & "', "
		xSql = xSql & "        確認ﾕｰｻﾞID = '" & Session("LOGONID") & "', "
		xSql = xSql & "        月度PA = '" & apGetudo & "', "
		xSql = xSql & "        確認日時PA = '" & cfSetDatetime() & "', "
		xSql = xSql & "        確認ﾕｰｻﾞIDPA = '" & Session("LOGONID") & "' "
		End If
		'社員の場合
		If apTaisyoFlg = "1" Then
		xSql = xSql & "        月度 = '" & apGetudo & "', "
		xSql = xSql & "        確認日時 = '" & cfSetDatetime() & "', "
		xSql = xSql & "        確認ﾕｰｻﾞID = '" & Session("LOGONID") & "' "
		End If
		'PAの場合
		If apTaisyoFlg = "2" Then
		xSql = xSql & "        月度PA = '" & apGetudo & "', "
		xSql = xSql & "        確認日時PA = '" & cfSetDatetime() & "', "
		xSql = xSql & "        確認ﾕｰｻﾞIDPA = '" & Session("LOGONID") & "' "
		End If
		xSql = xSql & "  WHERE 企業CD = " & apKigyoCd
		xSql = xSql & "    AND 店舗CD = " & apTenpoCd
	End If

    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateTenpoCheck(tenpocheck.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select
	
	afUpdateTenpoCheck = True
		
End Function

Function afGetKakuninData()
'************************************************************************
'*  関数名　　　  : Function afGetKakuninData()
'*  機能概要　　  : 対象店舗の勤怠確認ﾃﾞｰﾀを取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xTempIdx
Dim xResultCode

	afGetKakuninData = False
		
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     対象店舗.所属企業CD, "
	xSql = xSql & "     対象店舗.表示企業CD, "
	xSql = xSql & "     対象店舗.店舗CD, "
	xSql = xSql & "     対象店舗.店舗名称, "
	xSql = xSql & "     対象店舗.勤怠確認区分, "
	xSql = xSql & "     CASE WHEN ISNULL( B_勤怠確認F.月度 , '' ) = '' AND ISNULL( B_勤怠確認F.月度PA , '' ) = '' THEN '' "
	xSql = xSql & "          WHEN ISNULL( B_勤怠確認F.月度 , '' ) <> '' AND ISNULL( B_勤怠確認F.月度PA , '' ) = '' THEN B_勤怠確認F.月度 "
	xSql = xSql & "          WHEN ISNULL( B_勤怠確認F.月度 , '' ) = '' AND ISNULL( B_勤怠確認F.月度PA , '' ) <> '' THEN B_勤怠確認F.月度PA "
	xSql = xSql & "          ELSE Left (CONVERT( VARCHAR , Dateadd ( month , 1 , (CASE WHEN B_勤怠確認F.月度 < B_勤怠確認F.月度PA THEN B_勤怠確認F.月度 ELSE B_勤怠確認F.月度PA END) + '/01' ), 111 ),7) END AS 月度, "
	xSql = xSql & "     CASE WHEN ISNULL( B_勤怠確認F.確認日時 , '' ) = '' THEN 0 WHEN ISNULL( B_勤怠確認F.確認日時PA , '' ) = '' OR B_勤怠確認F.月度 > B_勤怠確認F.月度PA THEN 1 ELSE 0 END AS 確認日時表示ﾌﾗｸﾞ, "
	xSql = xSql & " 	CASE WHEN ISNULL( B_勤怠確認F.確認日時PA , '' ) = '' THEN 0 WHEN ISNULL( B_勤怠確認F.確認日時 , '' ) = '' OR B_勤怠確認F.月度 < B_勤怠確認F.月度PA THEN 1 ELSE 0 END AS 確認日時PA表示ﾌﾗｸﾞ, "
	xSql = xSql & "     0 AS 店舗数 "
	xSql = xSql & " FROM ( "
	'===対象店舗===================================================
	xSql = xSql & "    SELECT "
	xSql = xSql & "         M_店舗.企業CD AS 所属企業CD, "
	xSql = xSql & "         CASE WHEN FC企業修正.企業CD IS NULL THEN ISNULL( 企業修正.企業CD , 0 ) ELSE FC企業修正.企業CD END AS 表示企業CD, "
	xSql = xSql & "         M_店舗.店舗CD, "
	xSql = xSql & "         M_店舗.店舗名称, "
	xSql = xSql & "         CASE WHEN FC企業修正.企業CD IS NULL THEN ISNULL( 企業修正.勤怠確認区分 , 0 ) ELSE FC企業修正.勤怠確認区分 END AS 勤怠確認区分 "
	xSql = xSql & "     FROM ( "
	xSql = xSql & "        SELECT "
	xSql = xSql & "             M_店舗.企業CD, "
	xSql = xSql & "             M_店舗.店舗CD, "
	xSql = xSql & "             M_店舗.FCｵｰﾅｰ企業CD, "
	xSql = xSql & "             M_店舗.店舗名称 "
	xSql = xSql & "         FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & "   LEFT JOIN M_店舗詳細 WITH(NOLOCK)"
	xSql = xSql & "          ON M_店舗.企業CD = M_店舗詳細.企業CD "
	xSql = xSql & "         AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "   LEFT JOIN M_企業修正 WITH(NOLOCK)"
	xSql = xSql & "          ON M_店舗.企業CD = M_企業修正.企業CD "
	
	xSql = xSql & "       WHERE M_店舗.企業CD = " & apKigyoCd
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
	xSql = xSql & "           AND M_店舗.店舗CD = " & CLng(Trim(CStr(Session("wk_BrcCD"))))
	End If
	If CLng(Right(Session("PROCID"),1)) = 1 Then
	xSql = xSql & " 		  AND M_店舗.FCｵｰﾅｰ企業CD = " & CLng(Trim(CStr(Session("wk_ComCD"))))
	End If
	xSql = xSql & "         AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' THEN CONVERT( VARCHAR , DATEADD ( MONTH , M_企業修正.終了店舗表示期間 , M_店舗詳細.aspitデータ終了日付 ), 111 ) "
	xSql = xSql & "              ELSE '9999/99/99' END ) >= '" & Format(now,"yyyy/mm/dd") & "' "
	xSql = xSql & "         )M_店舗 "
	'===企業修正(企業用)===========================================
	xSql = xSql & "     LEFT JOIN ( "
	xSql = xSql & "        SELECT "
	xSql = xSql & "             M_企業.企業CD, "
	xSql = xSql & "             勤怠確認区分 "
	xSql = xSql & "         FROM M_企業 WITH(NOLOCK)"
	xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK)"
	xSql = xSql & "          ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & " 	  WHERE M_企業.企業CD = " & apKigyoCd
	xSql = xSql & "         )企業修正 "
	xSql = xSql & "      ON M_店舗.企業CD = 企業修正.企業CD "
	'===企業修正(FCｵｰﾅｰ企業用)=====================================
	xSql = xSql & "     LEFT JOIN ( "
	xSql = xSql & "        SELECT "
	xSql = xSql & "             M_企業.企業CD, "
	xSql = xSql & "             勤怠確認区分 "
	xSql = xSql & "         FROM M_企業 WITH(NOLOCK)"
	xSql = xSql & "  INNER JOIN M_企業修正 WITH(NOLOCK)"
	xSql = xSql & "          ON M_企業.企業CD = M_企業修正.企業CD "
	xSql = xSql & "       WHERE ＦＣ店舗設定 = 1 "
	xSql = xSql & "         )FC企業修正     "
	xSql = xSql & "       ON M_店舗.FCｵｰﾅｰ企業CD = FC企業修正.企業CD "
	xSql = xSql & "     )対象店舗 "
	'===B_勤怠確認F===============================================
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,月度,月度PA,確認日時,確認日時PA  "
	xSql = xSql & "              FROM B_勤怠確認F WITH(NOLOCK)"
	xSql = xSql & "             WHERE 企業CD = " & apKigyoCd
	xSql = xSql & "            )B_勤怠確認F "
	xSql = xSql & "        ON 対象店舗.所属企業CD = B_勤怠確認F.企業CD "
	xSql = xSql & "       AND 対象店舗.店舗CD = B_勤怠確認F.店舗CD "
	'==WHERE句=====================================================
	xSql = xSql & " WHERE "
	xSql = xSql & " 	勤怠確認区分 > 0 "
	xSql = xSql & " ORDER BY 表示企業CD,店舗CD "

    If cfConnectDatabase = False Then	
	    apintMsgCd = P_CON_ERROR_RETRY
	    Exit Function
    End If	
	
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apKakuninDataCnt, apKakuninDataTbl, "afGetKakuninData(tenpocheck.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
		If apKakuninDataCnt = 1 Then
		    apKakuninDataTbl(8,0) = 1
		Else
		   	xCnt = 0     '企業毎の店舗数
			xTempIdx = 0 'ﾌﾞﾚｰｸした企業の先頭配列ｲﾝﾃﾞｯｸｽ
				
			For xIdx = 0 To Ubound(apKakuninDataTbl,2) 
			    '***ｲﾝﾃﾞｯｸｽ=最終行***
			    If xIdx = Ubound(apKakuninDataTbl,2) Then
			        If xCnt = 0 Then
						xCnt = 1
					Else
						xCnt = xCnt + 1
			        End If
					apKakuninDataTbl(8,xTempIdx) = xCnt
			    Else
			    '***ｲﾝﾃﾞｯｸｽ<最終行***
					'企業CDが同じ場合、店舗数をｶｳﾝﾄ
					If Clng(apKakuninDataTbl(1,xIdx)) = Clng(apKakuninDataTbl(1,xIdx + 1)) Then
						xCnt = 	xCnt + 1
					Else
					'企業CDが異なる場合、店舗数を先頭配列にｾｯﾄ
						xCnt = 	xCnt + 1
					    apKakuninDataTbl(8,xTempIdx) = xCnt
					    xCnt = 0
						xTempIdx = 	xIdx + 1
					End If
				End If
			Next
		End If
    Case SQL_DATA_NONE
		apintMsgCd = 10
        Call cfCloseDatabase
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Call cfCloseDatabase
        Exit Function
    End Select
    
    Call cfCloseDatabase
	
	afGetKakuninData = True

End Function


Sub asMakeHtml()
'************************************************************************
'*  関数名　　　  : Sub asMakeHtml()
'*  機能概要　　  : 店舗確認HTML
'*	引数		  : 無し
'*  戻り値　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'************************************************************************
Dim xIdx
Dim xSelIdx
Dim xYear 
Dim xMonth
Dim xControl1 
Dim xControl2

	xYear  = Clng(Left(Format(now,"yyyy/mm"),4))
	xMonth = Clng(Right(Format(now,"yyyy/mm"),2))
	apstrDate  = Cstr(Format(now,"yyyy/mm"))
%>
<form name="frmTenpoKakunin">
	<div id="div_convert_sub_title" class="common_search_div_title">
		<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
		<div style="float: left;">店舗確認</div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="PopupCloser img_right img_button" onclick="cfClosePopup();" />
		<div style="clear:both;"></div>
	</div>
		<table width="620px"  style="margin-left:12px; margin-right: 20px;">
			<tr >
				<td class="font_red">※確認後は勤怠入力できなくなります。</td>
			</tr>
		</table>
		<table width="620px" class="tbl_radius tbl_shadow tbl_border" style="margin-left:12px; margin-right: 20px;">
		<%For xIdx = 0 To Ubound(apKakuninDataTbl,2)
			xControl1 = ""
			xControl2 = ""
			%>
			<tr>
				<%If Clng(apKakuninDataTbl(8,xIdx)) > 0 Then%>
				<td class="cell_header cell_left" rowspan="<%=apKakuninDataTbl(8,xIdx)%>" width="70px">対象店舗</td>
				<%End If%>
			<!-- 店舗名 -->
				<td class="cell_field cell_left"  width="160px"><%=apKakuninDataTbl(3,xIdx)%></td>
			<!-- 月度 -->
				<td class="cell_field cell_center"  width="170px">
				<%If Cstr(apKakuninDataTbl(5,xIdx)) = "" Then%>
					<select id="idKensakuY_<%=xIdx%>" name="selKensakuY" onchange="asSetDate(<%=xIdx%>);">
						<%For xSelIdx = (xYear -1) To xYear%>
						<option value="<%=xSelIdx%>" <%If xSelIdx=xYear Then Response.Write("selected") End If%>><%=xSelIdx%></option>
						<%Next%>
					</select>年
					<select id="idKensakuM_<%=xIdx%>" name="selKensakuM" onchange="asSetDate(<%=xIdx%>);">
							<%For xSelIdx = 1 To 12%>
							<option value="<%=Right("0" & xSelIdx, 2)%>" <%If xSelIdx=xMonth Then Response.Write("selected") End If%>><%=xSelIdx%></option>
							<%Next%>
					</select> 月度
				<%Else%>
					<%=Left(apKakuninDataTbl(5,xIdx),4)%>年<%=CLng(Right(apKakuninDataTbl(5,xIdx),2))%>月度
				<%End If%>
				</td>
			<!-- 勤怠締確認 -->
			<!-- 2：社員/PA -->
				<%If CLng(apKakuninDataTbl(4,xIdx)) = 2 Then%> 				
					<td class="cell_field cell_center font_bold font_blue" width="100px" id="hidcheck1_<%=xIdx%>" value ="<%=apKakuninDataTbl(6,xIdx)%>">
						<%If CLng(apKakuninDataTbl(6,xIdx)) = 1 Then%>
							確認済
						<%Else%>
						<img src="<% = G_CON_IMG_BTN_EMPLOYEE_CHECK %>" class="img_button" alt="社員確認" onclick="asTenpoCheck(<%=xIdx%>,1);" <%%>/></td>
						<%End If%>
					<td class="cell_field cell_center font_bold font_blue" width="100px" id="hidcheck2_<%=xIdx%>" value ="<%=apKakuninDataTbl(7,xIdx)%>">
						<%If CLng(apKakuninDataTbl(7,xIdx)) = 1 Then%>
							確認済
						<%Else%>
							<img src="<% = G_CON_IMG_BTN_PA_CHECK %>" class="img_button" alt="PA確認" onclick="asTenpoCheck(<%=xIdx%>,2);" /></td>
						<%End If%>
				<%Else%>
			<!-- 1：従業員 3：店舗 -->	
					<td class="cell_field cell_left font_bold font_blue" width="200px" id="hidcheck1_<%=xIdx%>" value ="<%=apKakuninDataTbl(6,xIdx)%>" colspan="2">
					&nbsp;&nbsp;<img src="<% = G_CON_IMG_BTN_CHECK %>" class="img_button" alt="店舗確認" onclick="asTenpoCheck(<%=xIdx%>,0);" /></td>
				<%End If%>
			</tr>
			
			<!-- 隠し項目 -->
			<input type="hidden" id="hidTenpoCd_<%=xIdx%>"   name="hidTenpoCd"   value = "<%=apKakuninDataTbl(2,xIdx)%>">
			<input type="hidden" id="hidKintaiKbn_<%=xIdx%>" name="hidKintaiKbn" value = "<%=apKakuninDataTbl(4,xIdx)%>">
			<input type="hidden" id="hidGetudo_<%=xIdx%>"    name="hidGetudo"    value = <%If apKakuninDataTbl(5,xIdx) <> "" Then%>"<%=apKakuninDataTbl(5,xIdx)%>"<%Else%>"<%=Format(now,"yyyy/mm")%>"<%End If%>>
			
		<%Next%>
		</table>

		<!-- 隠し項目 -->
		<input type="hidden" id="hidTenpoKigyoCd"  name="hidKigyoCd"  value="<%=apKigyoCd%>">
		<br>
</form>

<%
	Call asTenpoCheckJavaScript()
	
End Sub
%>

<%
Sub asTenpoCheckJavaScript()
'************************************************************************
'*  関数名　　　  : Sub asTenpoCheckJavaScript()
'*  機能概要　　  : 店舗確認画面のJavaScript作成
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
%>
<script type="text/javascript" language="JavaScript">
<!--
//=======================================================================
//  機能概要　　  : 月度を設定
//  引数    　　  : vIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function asSetDate(xIdx) 
{
	$("#hidGetudo_" + xIdx).val($("#idKensakuY_" + xIdx).val() + '/' + $("#idKensakuM_" + xIdx).val());
}

//=======================================================================
//  機能概要　　  : 店舗確認処理
//  引数    　　  : vIdx：対象行ｲﾝﾃﾞｯｸｽ
//          　　  : vFlg：0[従業員確認][店舗確認] 1[社員確認] 2[PA確認]
//=======================================================================
function asTenpoCheck(xIdx,xFlg) {
var agstrDate
var xProcID = $("#hidProcID").val();
agstrDate = '<%=apstrDate%>'
	
　　//未来の確認ﾁｪｯｸ
	if ( agstrDate <  $("#hidGetudo_" + xIdx).val()){
		alert("来月以降の確認はできません。");
		return;
	}
		
	//更新確認
	if(confirm(MSG_COMF003)==false){return};
	
	var xDataMap = {
	    ShoriMode: 1
		, KigyoCd: $("#hidTenpoKigyoCd").val()
		, TenpoCd: $("#hidTenpoCd_" + xIdx).val()
		, TaisyoFlg: xFlg
		, Getudo: $("#hidGetudo_" + xIdx).val()
	}
    // 店舗確認画面読込み開始
	csAspitLoad({
	    selector: "#divTenpoCheck"
        , name: "asTenpoCheck"
        , url: "../tbf050/tenpocheck.asp"
        , data: xDataMap
        , procid: xProcID
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
        }
	});
}

//-->
</script>

<%
End Sub
%>


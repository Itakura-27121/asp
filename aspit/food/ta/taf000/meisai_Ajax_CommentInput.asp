<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			            <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->	                <% '共通SQL関数 %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_CommentInput.asp
'*  機能概要	: 売上ポータルのコメント入力部表示を行う
'*  備考		:
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*  更新履歴	: Rev 14.6.26 全日付にてコメント入力可能に変更 by酒匂
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'*				: Rev 21.7.30 【保守対応】 No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
    Dim apintCommentCnt
    Dim aparrCommentTbl()
	Dim apstrGatsudoStartDate	'当月度開始日
	Dim apstrGatsudoEndDate		'当月度終了日
	Dim apstrPrevDate			'前のコメント日付
	Dim apstrNextDate			'次のコメント日付
	Dim apstrTenpoComment		'店舗コメント
	Dim apstrTenpoUpdDate		'店舗コメント更新日時
	Dim apstrHonbuComment		'本部コメント
	Dim apstrHonbuUpdDate		'本部コメント更新日時
	Dim apblnTenpoFlag			'店舗コメント入力フラグ
	Dim apblnHonbuFlag			'本部コメント入力フラグ
	
	'引継値格納変数
	Dim apstrLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonKigyoType	'ログオン企業種別
	Dim apstrLogonUserId	'ログオンユーザID
	Dim apstrTenpoIndex		'店舗インデックス
	Dim apstrFcMode			'FCモード
	Dim apintKessanDay		'決算日(d)
	Dim apstrTargetDate		'対象日(yyyy/mm/dd)
	
	'変数初期化
	apstrGatsudoStartDate = ""
	apstrGatsudoEndDate   = ""
	apstrPrevDate         = ""
	apstrNextDate         = ""
	apstrTenpoComment     = ""
	apstrTenpoUpdDate     = ""
	apstrHonbuComment     = ""
	apstrHonbuUpdDate     = ""
	apblnTenpoFlag        = False
	apblnHonbuFlag        = False
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	apstrLogonKigyoCd   = Trim(CStr(Request("hidLogonKigyoCd")))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	apstrTenpoIndex     = Trim(CStr(Request("hidTenpoIndex")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apintKessanDay      = CInt(Trim(CStr(Request("hidKessanDay"))))
	apstrTargetDate     = Trim(CStr(Request("hidTargetDay")))
	'当月度の開始日と最終日を取得
	If apintKessanDay = 99 Then
		apstrGatsudoStartDate = Left(apstrTargetDate, 7) & "/01"
		apstrGatsudoEndDate   = Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrTargetDate, 7) & "/01")), "yyyy/mm/dd")
	Else
		apstrGatsudoStartDate = Format(DateAdd("m", -1, Left(apstrTargetDate, 7) & "/01"), "yyyy/mm") & "/" & Right("0" & (apintKessanDay+1), 2)
		apstrGatsudoEndDate   = Left(apstrTargetDate, 8) & Right("0" & apintKessanDay, 2)
		If (apintKessanDay < CInt(Right(apstrTargetDate, 2))) Then
			apstrGatsudoStartDate =  Format(DateAdd("m", 1, apstrGatsudoStartDate), "yyyy/mm/dd")
			apstrGatsudoEndDate   =  Format(DateAdd("m", 1, apstrGatsudoEndDate), "yyyy/mm/dd")
		End If
	End If
	
	
	'--------------------------------------------------------
	' 日付遷移ボタンの表示可否チェック
	'--------------------------------------------------------
'	'前の日チェック
'	xSql = ""
'	xSql = xSql & "SELECT TOP 1 売上日"
'	xSql = xSql & "  FROM A_日別売上F"
'	xSql = xSql & " INNER JOIN"
'	xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, 0, apstrTenpoIndex)
'	xSql = xSql & "       ) WK_選択店舗"
'	xSql = xSql & "    ON A_日別売上F.企業CD = WK_選択店舗.企業CD"
'	xSql = xSql & "   AND A_日別売上F.店舗CD = WK_選択店舗.店舗CD"
'	xSql = xSql & " WHERE 売上日 < '" & apstrTargetDate & "'"
'	xSql = xSql & "   AND 売上日 >= '" & apstrGatsudoStartDate & "'"
'	xSql = xSql & " ORDER BY 売上日 DESC"
'	'SQL実行
'	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
'		Case SQL_NG
'			Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentInput.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
'			Response.End()
'		Case SQL_SUCCESS
'			apstrPrevDate = xTempTbl(0, 0)
'	End Select
'	'次の日チェック
'	xSql = ""
'	xSql = xSql & "SELECT TOP 1 売上日"
'	xSql = xSql & "  FROM A_日別売上F"
'	xSql = xSql & " INNER JOIN"
'	xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, 0, apstrTenpoIndex)
'	xSql = xSql & "       ) WK_選択店舗"
'	xSql = xSql & "    ON A_日別売上F.企業CD = WK_選択店舗.企業CD"
'	xSql = xSql & "   AND A_日別売上F.店舗CD = WK_選択店舗.店舗CD"
'	xSql = xSql & " WHERE 売上日 > '" & apstrTargetDate & "'"
'	xSql = xSql & "   AND 売上日 <= '" & apstrGatsudoEndDate & "'"
'	xSql = xSql & " ORDER BY 売上日 ASC"
'	'SQL実行
'	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
'		Case SQL_NG
'			Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentInput.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
'			Response.End()
'		Case SQL_SUCCESS
'			apstrNextDate = xTempTbl(0, 0)
'	End Select
	
	
	'売上データの有無にかかわらず日付遷移可能に変更　Rev 14.6.26
	'前の日
	If apstrGatsudoStartDate = apstrTargetDate Then
	    apstrPrevDate = ""
	Else
	    apstrPrevDate = Format(DateAdd("d",-1,apstrTargetDate), "yyyy/mm/dd")
	End If
	'次の日
	If apstrGatsudoEndDate = apstrTargetDate Then
	    apstrNextDate = ""
	Else
	    apstrNextDate = Format(DateAdd("d",1,apstrTargetDate), "yyyy/mm/dd")
	End If	    
	
	
	'--------------------------------------------------------
	' コメント取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT IsNull(店舗ｺﾒﾝﾄ, '')"
	xSql = xSql & "     , IsNull(店舗更新日付, '')"
	xSql = xSql & "     , IsNull(本部ｺﾒﾝﾄ, '')"
	xSql = xSql & "     , IsNull(本部更新日付, '')"
	xSql = xSql & "     , WK_選択店舗.企業CD"
	xSql = xSql & "     , WK_選択店舗.店舗CD"
	xSql = xSql & "  FROM A_日別ｺﾒﾝﾄF"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, 0, apstrTenpoIndex)
	xSql = xSql & "       ) WK_選択店舗"
	xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = WK_選択店舗.店舗CD"
	xSql = xSql & " WHERE A_日別ｺﾒﾝﾄF.売上日 = '" & apstrTargetDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, apintCommentCnt, aparrCommentTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentInput.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
			Response.End()
		Case SQL_SUCCESS
			apstrTenpoComment = aparrCommentTbl(0, 0)
			apstrTenpoUpdDate = aparrCommentTbl(1, 0)
			apstrHonbuComment = aparrCommentTbl(2, 0)
			apstrHonbuUpdDate = aparrCommentTbl(3, 0)
	End Select
	
	'--------------------------------------------------------
	' コメント編集フラグセット
	'--------------------------------------------------------
	If (apstrFcMode = "0") And (apstrLogonKigyoType = "4") Then
		'店舗ログオンの場合、店舗コメントの編集可
		apblnTenpoFlag = True
	Else
		'本部ログオンの場合、コメント編集条件を取得
		xSql = ""
		Select Case apstrFcMode
			Case "0"		'企業本部ログオン時
				xSql = xSql & "SELECT M_売上基本.*"
				xSql = xSql & "  FROM M_売上基本"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, 0, apstrTenpoIndex)
				xSql = xSql & "       ) WK_選択店舗"
				xSql = xSql & "    ON M_売上基本.企業CD = WK_選択店舗.企業CD"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       M_店舗"
				xSql = xSql & "    ON WK_選択店舗.企業CD = M_店舗.企業CD"
				xSql = xSql & "   AND WK_選択店舗.店舗CD = M_店舗.店舗CD"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (SELECT DISTINCT 企業CD, 店舗CD FROM M_SVR担当店舗) M_SVR担当店舗"
				xSql = xSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
				xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
				xSql = xSql & " WHERE (   M_売上基本.コメント入力 = 0"
				xSql = xSql & "        OR (M_売上基本.コメント入力 = 1 AND M_SVR担当店舗.企業CD Is Null)"
				xSql = xSql & "        OR (M_売上基本.コメント入力 = 2 AND M_店舗.真FC区分 = 0)"
				xSql = xSql & "       )"
			Case "1", "2"	'FC本部ログオン時
				xSql = xSql & "SELECT M_売上基本.*"
				xSql = xSql & "  FROM M_売上基本"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, 0, apstrTenpoIndex)
				xSql = xSql & "       ) WK_選択店舗"
				xSql = xSql & "    ON M_売上基本.企業CD = WK_選択店舗.企業CD"
				xSql = xSql & " WHERE M_売上基本.コメント入力 = 2"
			Case "3"		'SVRログオン時
				xSql = xSql & "SELECT M_売上基本.*"
				xSql = xSql & "  FROM M_売上基本"
				xSql = xSql & " INNER JOIN"
				xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, 0, apstrTenpoIndex)
				xSql = xSql & "       ) WK_選択店舗"
				xSql = xSql & "    ON M_売上基本.企業CD = WK_選択店舗.企業CD"
				xSql = xSql & " WHERE M_売上基本.コメント入力 = 1"
		End Select
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentInput.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
				Response.End()
			Case SQL_SUCCESS
				apblnHonbuFlag = True
		End Select
	End If
	
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>

<%'日付へッダ%>
<div id="idCommentInputHeader">
	<table>
	<tr>
		<td id="idCommentInputHeader_Prev">
			<%If apstrPrevDate <> "" Then%>
			<input type="button" value="<<　<%= Mid(apstrPrevDate,6,2)%>月<%= Right(apstrPrevDate,2)%>日">
			<%Else%>
			&nbsp;
			<%End If%>
		</td>
		<td id="idCommentInputHeader_Day">
			<%= Left(apstrTargetDate, 4)%>年<%= CInt(Mid(apstrTargetDate, 6, 2))%>月<%= CInt(Right(apstrTargetDate, 2))%>日
		</td>
		<td id="idCommentInputHeader_Next">
			<%If apstrNextDate <> "" Then%>
			<input type="button" value="<%= Mid(apstrNextDate,6,2)%>月<%= Right(apstrNextDate,2)%>日　>>">
			<%Else%>
			&nbsp;
			<%End If%>
		</td>
	</tr>
	</table>
</div>
<Input type="hidden" id="hidCommentPrevDate"  value="<%= apstrPrevDate%>">
<Input type="hidden" id="hidCommentNextDate"  value="<%= apstrNextDate%>">

<%'店舗コメント%>
<table id="idCommentInputTenpoMain" class="tbl_radius">
<tr>
	<td>
		<table>
		<tr>
			<td id="idCommentInputTenpoMain_Comment" class="CommentLineBreak" colspan="2">
				<%If apblnTenpoFlag = True Then%>
				<textarea id="idTenpoCommentTextarea" class="CommentLineBreak"onkeyup="asWordsCount(this.value)" style="height:150px;"><%= apstrTenpoComment%></textarea>
				<%Else%>
				<%= Replace(apstrTenpoComment, vbCrLf, "<br>")%>
				<%End If%>
			</td>
		</tr>
            <%If apblnTenpoFlag = True Then%>
                <tr>
                    <td>
                    現在全角 <span id="idCommentInputWordsCountSum"></span>文字（最大全角300文字） ※改行は全角１文字としてｶｳﾝﾄします。
                    </td>
                </tr>
            <%End If%>
		<tr>
			<td id="idCommentInputTenpoMain_Info">
				<%If apstrTenpoUpdDate <> "" Then%>
				<%= Left(apstrTenpoUpdDate, 16)%>&nbsp;
                    <%
                    If apintCommentCnt <> 0 Then
                        If aparrCommentTbl(0,0) = "" Then%>
                        取消
                        <%Else%>
                        更新
                        <%End If
                    End If
                    %>
				<%End If%>
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>


<%'本部コメント%>
<div id="idCommentInputHonbuHeader">
	○本部からのコメント
</div>

<table id="idCommentInputHonbuMain" class="tbl_radius">
<tr>
	<td>
		<table>
		<tr>
			<td id="idCommentInputHonbuMain_Comment" class="CommentLineBreak" colspan="2">
				<%If apblnHonbuFlag = True Then%>
				<textarea id="idHonbuCommentTextarea" class="CommentLineBreak"onkeyup="asWordsCount(this.value)"  style="height:150px;"><%= apstrHonbuComment%></textarea>
				<%Else%>
				<%= Replace(apstrHonbuComment, vbCrLf, "<br>")%>
				<%End If%>
			</td>
		</tr>
		<tr>
            <%If apblnHonbuFlag = True Then%>
		    <tr>
                <td>
                    現在全角 <span id="idCommentInputWordsCountSum"></span>文字（最大全角300文字） ※改行は全角１文字としてｶｳﾝﾄします。
                </td>
            </tr>
            <%End If%>
		<tr>
			<td id="idCommentInputHonbuMain_Info">
				<%If apstrHonbuUpdDate <> "" Then%>
				<%= Left(apstrHonbuUpdDate, 16)%>&nbsp;
                    <%
                    If apintCommentCnt <> 0 Then
                        If aparrCommentTbl(2,0) = "" Then%>
                        取消
                        <%Else%>
                        更新
                        <%End If
                    End If
                    %>
				<%End If%>
			</td>
		</tr>
		</table>
	</td>
</tr>
</table>



<%'更新ボタン%>
<%If (apblnTenpoFlag = True) Or (apblnHonbuFlag = True) Then%>
<div id="idCommentInputUpdateWrapper">
	<img src="<%= G_CON_IMG_BTN_SUB_UPDATE%>" class="img_button" alt="更新">
</div>
<Input type="hidden" id="hidCommentHonbuFlag"  value="<%= cfIIf(apblnHonbuFlag, "true", "false")%>">
<Input type="hidden" id="hidCommentTenpoIndex" value="<%= apstrTenpoIndex%>">
<Input type="hidden" id="hidCommentTargetDate" value="<%= apstrTargetDate%>">
<Input type="hidden" id="hidCommentIndex" value="<%= Trim(CStr(Request("hidIndex")))%>">
<Input type="hidden" id="hidCommentWeekDay" value="<%= Trim(CStr(Request("hidWeekDay")))%>">
<Input type="hidden" id="hidCommentUpdDate" value="<%= cfIIf(apblnHonbuFlag, apstrHonbuUpdDate, cfIIf(apblnTenpoFlag, apstrTenpoUpdDate,""))%>">
<%End If%>
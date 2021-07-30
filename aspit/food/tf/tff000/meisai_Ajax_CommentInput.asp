<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_CommentInput.asp
'*  機能概要	: 小口現金ポータルのコメント入力部表示を行う
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 16.10.6 No.16_050 売上カレンダーコメント入力数の拡大対応 by 力久
'*				: Rev 21.7.30 【保守対応】 No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'************************************************************************
%>
<!-- Rev 16.10.6 meisai_Ajax_CommentInput.asp -->
<%

	Dim apstrSql
	Dim apTempCnt
	Dim apTempTbl()
    Dim apintCommentCnt
    Dim aparrCommentTbl()
	Dim apstrPrevDate			'前のコメント日付
	Dim apstrNextDate			'次のコメント日付
	Dim apstrTenpoComment		'店舗コメント
	Dim apstrTenpoUpdDate		'店舗コメント更新日時
	Dim apstrHonbuComment		'本部コメント
	Dim apstrHonbuUpdDate		'本部コメント更新日時
	Dim apblnTenpoFlag			'店舗コメント入力フラグ
	Dim apblnHonbuFlag			'本部コメント入力フラグ
	
	'引継値格納変数
	Dim aplngLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonKigyoType	'ログオン企業種別
	Dim apstrLogonUserId	'ログオンユーザID
	Dim aplngSelKigyoCd     '選択企業CD
	Dim apstrTenpoIndex		'店舗インデックス
	Dim apstrFcMode			'FCモード
	Dim apstrTargetDate		'対象日(yyyy/mm/dd)
	
	Dim apstrPortal_SessionID
	
	'変数初期化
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
	aplngLogonKigyoCd     = CLng(Trim(CStr(Request("hidLogonKigyoCd"))))
	apstrLogonKigyoType   = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId      = Trim(CStr(Request("hidLogonUserId")))
	aplngSelKigyoCd       = CLng(Trim(CStr(Request("hidSelKigyoCd"))))
	apstrTenpoIndex       = Trim(CStr(Request("hidTenpoIndex")))
	apstrFcMode           = Trim(CStr(Request("hidFcMode")))
	apstrTargetDate       = Trim(CStr(Request("hidTargetDay")))	
	apstrPortal_SessionID = Trim(CStr(Session("PROCID")))
	
	'--------------------------------------------------------
	' 日付遷移ボタンの表示
	'--------------------------------------------------------
	apstrPrevDate = dateadd("d", -1, apstrTargetDate)
	apstrNextDate = dateadd("d", 1, apstrTargetDate)
	
	
	'--------------------------------------------------------
	' コメント取得
	'--------------------------------------------------------
	apstrSql = ""
	apstrSql = apstrSql & "SELECT IsNull(店舗ｺﾒﾝﾄ, '')"
	apstrSql = apstrSql & "     , IsNull(店舗更新日付, '')"
	apstrSql = apstrSql & "     , IsNull(本部ｺﾒﾝﾄ, '')"
	apstrSql = apstrSql & "     , IsNull(本部更新日付, '')"
	apstrSql = apstrSql & "     , WK_選択店舗.企業CD"
	apstrSql = apstrSql & "     , WK_選択店舗.店舗CD"
	apstrSql = apstrSql & "  FROM A_日別ｺﾒﾝﾄF WITH(NOLOCK)"
	apstrSql = apstrSql & " INNER JOIN"
	apstrSql = apstrSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apstrTenpoIndex)
	apstrSql = apstrSql & "       ) WK_選択店舗"
	apstrSql = apstrSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = WK_選択店舗.企業CD"
	apstrSql = apstrSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = WK_選択店舗.店舗CD"
	apstrSql = apstrSql & " WHERE A_日別ｺﾒﾝﾄF.売上日 = '" & apstrTargetDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(apstrSql, apintCommentCnt, aparrCommentTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentInput.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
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
		apstrSql = ""
		Select Case apstrFcMode
			Case "0"		'企業本部ログオン時
				'M_売上基本にデータが存在しない場合は入力可とする
				apstrSql = apstrSql & "SELECT M_売上基本.*"
				apstrSql = apstrSql & "  FROM M_売上基本 WITH(NOLOCK)"
				apstrSql = apstrSql & " INNER JOIN"
				apstrSql = apstrSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, 0, apstrTenpoIndex)
				apstrSql = apstrSql & "       ) WK_選択店舗"
				apstrSql = apstrSql & "    ON M_売上基本.企業CD = WK_選択店舗.企業CD"
				Select Case cfMkArraySearchData(apstrSql, apTempCnt, apTempTbl, True)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentInput.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
					Response.End()
				Case SQL_DATA_NONE
					apblnHonbuFlag = True
				Case SQL_SUCCESS
					apstrSql = ""
					apstrSql = apstrSql & "SELECT M_売上基本.*"
					apstrSql = apstrSql & "  FROM M_売上基本 WITH(NOLOCK)"
					apstrSql = apstrSql & " INNER JOIN"
					apstrSql = apstrSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, 0, apstrTenpoIndex)
					apstrSql = apstrSql & "       ) WK_選択店舗"
					apstrSql = apstrSql & "    ON M_売上基本.企業CD = WK_選択店舗.企業CD"
					apstrSql = apstrSql & "  LEFT JOIN"
					apstrSql = apstrSql & "       M_店舗 WITH(NOLOCK)"
					apstrSql = apstrSql & "    ON WK_選択店舗.企業CD = M_店舗.企業CD"
					apstrSql = apstrSql & "   AND WK_選択店舗.店舗CD = M_店舗.店舗CD"
					apstrSql = apstrSql & "  LEFT JOIN"
					apstrSql = apstrSql & "       (SELECT DISTINCT 企業CD, 店舗CD FROM M_SVR担当店舗 WITH(NOLOCK)) M_SVR担当店舗"
					apstrSql = apstrSql & "    ON M_店舗.企業CD = M_SVR担当店舗.企業CD"
					apstrSql = apstrSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD"
					apstrSql = apstrSql & " WHERE (   M_売上基本.コメント入力 = 0"
					apstrSql = apstrSql & "        OR (M_売上基本.コメント入力 = 1 AND M_SVR担当店舗.企業CD Is Null)"
					apstrSql = apstrSql & "        OR (M_売上基本.コメント入力 = 2 AND M_店舗.真FC区分 = 0)"
					apstrSql = apstrSql & "       )"
				End Select
			Case "1", "2"	'FC本部ログオン時
				apstrSql = apstrSql & "SELECT M_売上基本.*"
				apstrSql = apstrSql & "  FROM M_売上基本 WITH(NOLOCK)"
				apstrSql = apstrSql & " INNER JOIN"
				apstrSql = apstrSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apstrTenpoIndex)
				apstrSql = apstrSql & "       ) WK_選択店舗"
				apstrSql = apstrSql & "    ON M_売上基本.企業CD = WK_選択店舗.企業CD"
				apstrSql = apstrSql & " WHERE M_売上基本.コメント入力 = 2"
			Case "3"		'SVRログオン時
				apstrSql = apstrSql & "SELECT M_売上基本.*"
				apstrSql = apstrSql & "  FROM M_売上基本 WITH(NOLOCK)"
				apstrSql = apstrSql & " INNER JOIN"
				apstrSql = apstrSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, 0, apstrTenpoIndex)
				apstrSql = apstrSql & "       ) WK_選択店舗"
				apstrSql = apstrSql & "    ON M_売上基本.企業CD = WK_選択店舗.企業CD"
				apstrSql = apstrSql & " WHERE M_売上基本.コメント入力 = 1"
		End Select
		'SQL実行
		If apblnHonbuFlag = False Then
			Select Case cfMkArraySearchData(apstrSql, apTempCnt, apTempTbl, True)
				Case SQL_NG
					Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentInput.asp):" & err.Description & "【SQL】" & apstrSql, "Error", apstrPortal_SessionID)	
					Response.End()
				Case SQL_DATA_NONE
				Case SQL_SUCCESS
					apblnHonbuFlag = True
			End Select
		End If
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
				<textarea id="idTenpoCommentTextarea" class="CommentLineBreak" onkeyup="asWordsCount(this.value)"  style="height:150px;"><%= apstrTenpoComment%></textarea>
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
				<textarea id="idHonbuCommentTextarea" class="CommentLineBreak" onkeyup="asWordsCount(this.value)"  style="height:150px;"><%= apstrHonbuComment%></textarea>
				<%Else%>
                <%= Replace(apstrHonbuComment, vbCrLf, "<br>")%>
				<%End If%>
			</td>
		</tr>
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
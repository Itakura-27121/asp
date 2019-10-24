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
'*  ファイル名	: meisai_Ajax_Comment.asp
'*  機能概要	: 小口現金ポータルのコメント表示を行う
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
%>
<!-- Rev 12.10.16 meisai_Ajax_Comment.asp -->
<%

	Dim apblnPrevGatsudoFlag	'前の日が前月度フラグ
	Dim apblnNextGatsudoFlag	'次の日が次月度フラグ
	Dim apintPrevShiftDay		'前の日のシフト日数
	Dim apintPrevShiftMonth		'前の日のシフト月数
	Dim apintNextShiftDay		'次の日のシフト日数
	Dim apintNextShiftMonth		'次の日のシフト月数
	Dim apintLastDayOfMonth		'当月末日
	Dim apstrDay				'カレンダー用の「日」(シフト日数=99ならば99)
	
	Dim apstrCommentHonbu
	Dim apstrCommentTenpo
	Dim apstrTenpoName
	'引継値格納変数
	Dim aplngLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonKigyoType	'ログオン企業種別
	Dim apstrLogonUserId	'ログオンユーザID
	Dim aplngSelKigyoCd		'選択企業CD
	Dim apstrTenpoIndexCsv	'対象店舗インデックスのCSV
	Dim apstrGatsudo		'対象月度
	Dim apstrUriageDate		'売上日
	Dim apintShimeDay		'締日(d)

	Dim apintShiftMonth		'シフト月数
	Dim apintShiftDay		'シフト日数
	Dim apstrFcMode			'FCモード
	Dim apintUriageDateDay
	
	Dim apstrClass1
	Dim apstrClass2
	Dim apstrClass3
	
	'初期化
	apstrCommentHonbu = ""
	apstrCommentTenpo = ""
	apstrTenpoName = ""
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	aplngLogonKigyoCd   = CLng(Trim(CStr(Request("hidLogonKigyoCd"))))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	aplngSelKigyoCd     = CLng(Trim(CStr(Request("hidSelKigyoCd"))))
	apstrTenpoIndexCsv  = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apstrUriageDate     = Trim(CStr(Request("hidDefaultDay")))
	apintShimeDay       = CInt(Trim(CStr(Request("hidShimeDay"))))
	apintShiftMonth     = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apintShiftDay       = CInt(Trim(CStr(Request("hidShiftDay"))))
	apintUriageDateDay  = CInt(Right(apstrUriageDate, 2))
	
	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrUriageDate = Format(DateAdd("m", apintShiftMonth, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	If apintShiftDay = 99 Then
		apstrDay = "99"
		apintShiftDay = apintLastDayOfMonth - CInt(Right(apstrUriageDate, 2))
	End If
	If apintShiftDay <> 0 Then
		apstrUriageDate = Format(DateAdd("d", apintShiftDay, apstrUriageDate), "yyyy/mm/dd")
	End If
	apintLastDayOfMonth = Day(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")))
	If apstrDay <> "99" Then
		apstrDay = Right(apstrUriageDate, 2)
	End If
	
	'--------------------------------------------------------
	' コメント取得
	'--------------------------------------------------------
	If InStr(apstrTenpoIndexCsv, ",") = 0 Then
		'出力対象が単一店舗の場合のみ取得処理を実行
		If Not afGetComment() Then
			Response.End()
		End If
	End If
	
	'--------------------------------------------------------
	' 日付移動により月度が変わるか判断
	'--------------------------------------------------------
	Dim apintNowDay
	Dim apintLastDay
	apintNowDay = CInt(Right(apstrUriageDate, 2))
	If apintShimeDay = 99 Then
		'当月の末日を取得
		apintLastDay = CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
	Else
		apintLastDay = apintShimeDay
	End If
	'画面制御変数の初期化
	apblnPrevGatsudoFlag = False
	apblnNextGatsudoFlag = False
	apintPrevShiftDay    = apintShiftDay-1
	apintPrevShiftMonth  = apintShiftMonth
	apintNextShiftDay    = apintShiftDay+1
	apintNextShiftMonth  = apintShiftMonth
	'次の日が次月度に含まれる場合
	If (apintNowDay = apintLastDay) Then
		apblnNextGatsudoFlag = True
		If (apintShimeDay = "99") Then
			apintNextShiftDay = apintNextShiftDay - CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
		Else
			If apintShimeDay < apintUriageDateDay Then
				apintNextShiftDay = apintNextShiftDay - CInt(Right(Format(DateAdd("d", -1, Left(apstrUriageDate, 7) & "/01"), "yyyy/mm/dd"), 2))
			Else
				apintNextShiftDay = apintNextShiftDay - CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
			End If
		End If	
		apintNextShiftMonth  = apintNextShiftMonth + 1
	End If
	'前の日が前月度に含まれる場合
	If (apintShimeDay = 99 And apintNowDay = 1) Or ((apintLastDay + 1) = apintNowDay) Then
		apblnPrevGatsudoFlag = True
		If (apintShimeDay = "99") Then
			apintPrevShiftDay    = apintPrevShiftDay + CInt(Right(Format(DateAdd("d", -1, Left(apstrUriageDate, 7) & "/01"), "yyyy/mm/dd"), 2))
		Else
			If apintShimeDay < apintUriageDateDay Then
				apintPrevShiftDay    = apintPrevShiftDay + CInt(Right(Format(DateAdd("d", -1, Left(apstrUriageDate, 7) & "/01"), "yyyy/mm/dd"), 2))
			Else
				apintPrevShiftDay    = apintPrevShiftDay + CInt(Right(Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd"), 2))
			End If
		End If
		apintPrevShiftMonth  = apintPrevShiftMonth - 1
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'クラスを指定
	If (cfEqDeviceType(G_CON_DEVICE_PC) = true) Then
		apstrClass1 = "BlackBordMiddle"
		apstrClass2 = "BlackBordMiddle"
		apstrClass3 = "BlackBordMiddle"
	Else
		apstrClass1 = "BlackBordMiddleTiTle"
		apstrClass2 = "BlackBordMiddleComment"
		apstrClass3 = "BlackBordMiddle"
	End If

%>

<%'タブレット表示時の背景のズレをなくす為少しずつ上にシフトさせる%>
<table class="tbl_radius tbl_border" style="width:297px;">
	<%
	'****** コメントヘッダ ******
	%>
	<tr>
		<td id="idCommentHeader" nowrap>
			<img src="images/tf_arrow_left.gif" class="ShiftButtonPrev img_button" alt="前の日へ" WIDTH="26" HEIGHT="25">
			<img src="images/tf_arrow_right.gif" class="ShiftButtonNext img_button" alt="次の日へ" WIDTH="26" HEIGHT="25">
			<select id="idCommentHeaderY" class="CommentHeaderSelect" onchange="asjChangeCommentHeader()">
				<% Call csMakeNumberList((Year(Now)-2), (Year(Now)+1), 4, Left(apstrUriageDate, 4), NULL) %>
			</select>/<select id="idCommentHeaderM" class="CommentHeaderSelect" onchange="asjChangeCommentHeader()">
				<% Call csMakeNumberList(1, 12, 2, Mid(apstrUriageDate, 6, 2), NULL) %>
			</select>/<select id="idCommentHeaderD" class="CommentHeaderSelect" onchange="asjChangeCommentHeader()">
				<% Call csMakeNumberList(1, apintLastDayOfMonth, 2, apstrDay, NULL) %>
				<%
				If apstrDay = "99" Then
					Response.Write "<option value=""99"" selected>末日</option>" & vbCrLf
				Else
					Response.Write "<option value=""99"">末日</option>" & vbCrLf
				End If
				%>
			</select>
		</td>
	</tr>
	<input type="hidden" id="hidCommentHeaderShiftMonth" value="<%= apintShiftMonth%>">
	<input type="hidden" id="hidCommentHeaderPrevShiftMonth" value="<%= apintPrevShiftMonth%>">
	<input type="hidden" id="hidCommentHeaderNextShiftMonth" value="<%= apintNextShiftMonth%>">
	<input type="hidden" id="hidCommentHeaderPrevShiftDay" value="<%= apintPrevShiftDay%>">
	<input type="hidden" id="hidCommentHeaderNextShiftDay" value="<%= apintNextShiftDay%>">
	<input type="hidden" id="hidCommentHeaderPrevGatsudoFlg" value="<%= cfIIf(apblnPrevGatsudoFlag, "true", "false")%>">
	<input type="hidden" id="hidCommentHeaderNextGatsudoFlg" value="<%= cfIIf(apblnNextGatsudoFlag, "true", "false")%>">
</table>
<div class="BlackBordTop">
</div>
<div class="<% =apstrClass3 %> BlackBordUriageDay" style="position:relative; top:-1px;">
	<%= apstrUriageDate%>
</div>
<%If apstrCommentHonbu <> "" Then%>
<div class="<% =apstrClass1 %> BlackBordCommentHeader" style="position:relative; top:-2px;">
	◎本部からのコメント
</div>
<div class="<% =apstrClass2 %> BlackBordComment" style="position:relative; top:-3px;">
	<%= Replace(apstrCommentHonbu, vbCrLf, "<br>")%>
</div>
<%Else%>
<div class="<% =apstrClass3 %>" style="height:50px; position:relative; top:-3px;">

</div>
<%End If%>
<%If apstrCommentTenpo <> "" Then%>
<div class="<% =apstrClass1 %> BlackBordCommentHeader" style="position:relative; top:-4px;">
	◎<%= apstrTenpoName%>からのコメント
</div>
<div class="<% =apstrClass2 %> BlackBordComment" style="position:relative; top:-5px;">
	<%= Replace(apstrCommentTenpo, vbCrLf, "<br>")%>
</div>
<%Else%>
<div class="<% =apstrClass3 %>" style="height:50px; position:relative; top:-5px;">

</div>
<%End If%>
<div class="BlackBordBottom" style="position:relative; top:-6px;">
</div>
<input type="hidden" id="idHidCommentDate" value="<%= apstrUriageDate%>">

<%
Function afGetComment()
'************************************************************************
'*  関数名		: Function afGetComment() 
'*  機能概要	: 表示するコメントを取得する
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()

	afGetComment = False

	xSql = ""
	xSql = xSql & "SELECT IsNull(A_日別ｺﾒﾝﾄF.本部ｺﾒﾝﾄ, '')"
	xSql = xSql & "     , IsNull(A_日別ｺﾒﾝﾄF.店舗ｺﾒﾝﾄ, '')"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "  FROM A_日別ｺﾒﾝﾄF WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apstrTenpoIndexCsv)
	xSql = xSql & "       ) WK_選択店舗"
	xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = WK_選択店舗.店舗CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WITH(NOLOCK)"
	xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = M_店舗.店舗CD"
	xSql = xSql & " WHERE A_日別ｺﾒﾝﾄF.売上日 = '" & apstrUriageDate & "'"
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_Comment.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		Case SQL_SUCCESS
			apstrCommentHonbu = Trim(CStr(xTempTbl(0, 0)))
			apstrCommentTenpo = Trim(CStr(xTempTbl(1, 0)))
			apstrTenpoName = Trim(CStr(xTempTbl(2, 0)))
	End Select

	afGetComment = True

End Function
%>
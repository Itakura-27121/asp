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
'*  ファイル名	: meisai_Ajax_Comment.asp
'*  機能概要	: 売上ポータルのコメント表示を行う
'*  備考		:
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	
	Dim apstrCommentHonbu
	Dim apstrCommentTenpo
	Dim apstrTenpoName
	'引継値格納変数
	Dim apstrLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonKigyoType	'ログオン企業種別
	Dim apstrLogonUserId	'ログオンユーザID
	Dim apstrSelKigyoCd		'選択企業CD
	Dim apstrTenpoIndexCsv	'対象店舗インデックスのCSV
	Dim apstrGatsudo		'対象月度
	Dim apstrUriageDate		'売上日
	Dim apintShiftMonth		'シフト月数
	Dim apintShiftDay		'シフト日数
	Dim apstrFcMode			'FCモード
	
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
	apstrLogonKigyoCd   = Trim(CStr(Request("hidLogonKigyoCd")))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	apstrSelKigyoCd     = Trim(CStr(Request("hidSelKigyoCd")))
	apstrTenpoIndexCsv  = Trim(CStr(Request("hidTenpoIndexCsv")))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apstrUriageDate     = Trim(CStr(Request("hidDefaultDay")))
	apintShiftMonth     = CInt(Trim(CStr(Request("hidShiftMonth"))))
	apintShiftDay       = CInt(Trim(CStr(Request("hidShiftDay"))))
	'日付の整形
	If apintShiftMonth <> 0 Then
		apstrUriageDate = Format(DateAdd("m", apintShiftMonth, apstrUriageDate), "yyyy/mm/dd")
	End If
	If apintShiftDay = 99 Then
		apstrUriageDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(apstrUriageDate, 7) & "/01")), "yyyy/mm/dd")
	Else
		If apintShiftDay <> 0 Then
			apstrUriageDate = Format(DateAdd("d", apintShiftDay, apstrUriageDate), "yyyy/mm/dd")
		End If
	End If
	
	'--------------------------------------------------------
	' コメント取得
	'--------------------------------------------------------
	If InStr(apstrTenpoIndexCsv, ",") = 0 Then
		'出力対象が単一店舗の場合のみ取得処理を実行
		xSql = ""
		xSql = xSql & "SELECT IsNull(A_日別ｺﾒﾝﾄF.本部ｺﾒﾝﾄ, '')"
		xSql = xSql & "     , IsNull(A_日別ｺﾒﾝﾄF.店舗ｺﾒﾝﾄ, '')"
		xSql = xSql & "     , M_店舗.店舗名称"
		xSql = xSql & "  FROM A_日別ｺﾒﾝﾄF"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, apstrLogonKigyoCd, apstrLogonUserId, 0, apstrSelKigyoCd, apstrTenpoIndexCsv)
		xSql = xSql & "       ) WK_選択店舗"
		xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = WK_選択店舗.企業CD"
		xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = WK_選択店舗.店舗CD"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = M_店舗.企業CD"
		xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = M_店舗.店舗CD"
		xSql = xSql & " WHERE A_日別ｺﾒﾝﾄF.売上日 = '" & apstrUriageDate & "'"
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, True)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "(meisai_Ajax_Comment.asp):" & err.Description & "【SQL】" & xSql, "Error", "taf000")	
				Response.End()
			Case SQL_SUCCESS
				apstrCommentHonbu = Trim(CStr(xTempTbl(0, 0)))
				apstrCommentTenpo = Trim(CStr(xTempTbl(1, 0)))
				apstrTenpoName = Trim(CStr(xTempTbl(2, 0)))
		End Select
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>

<%'タブレット表示時の背景のズレをなくす為少しずつ上にシフトさせる%>
<div class="BlackBordTop">
</div>
<div class="BlackBordMiddle BlackBordUriageDay" style="position:relative; top:-1px;">
	<%= apstrUriageDate%>
</div>
<%If apstrCommentHonbu <> "" Then%>
<div class="BlackBordMiddle BlackBordCommentHeader" style="position:relative; top:-2px;">
	◎本部からのコメント
</div>
<div class="BlackBordMiddle BlackBordComment" style="position:relative; top:-3px;">
	<%= Replace(apstrCommentHonbu, vbCrLf, "<br>")%>
</div>
<%Else%>
<div class="BlackBordMiddle" style="height:50px; position:relative; top:-3px;">

</div>
<%End If%>
<%If apstrCommentTenpo <> "" Then%>
<div class="BlackBordMiddle BlackBordCommentHeader" style="position:relative; top:-4px;">
	◎<%= apstrTenpoName%>からのコメント
</div>
<div class="BlackBordMiddle BlackBordComment" style="position:relative; top:-5px;">
	<%= Replace(apstrCommentTenpo, vbCrLf, "<br>")%>
</div>
<%Else%>
<div class="BlackBordMiddle" style="height:50px; position:relative; top:-5px;">

</div>
<%End If%>
<div class="BlackBordBottom" style="position:relative; top:-6px;">
</div>


<!--
<table>
<tr>
	<td class="BlackBordTop">
	</td>
</tr>
<tr>
	<td class="BlackBordMiddle BlackBordUriageDay">
		<%= apstrUriageDate%>
	</td>
</tr>
<%If apstrCommentHonbu <> "" Then%>
<tr>
	<td class="BlackBordMiddle BlackBordCommentHeader">
		◎本部からのコメント
	</td>
</tr>
<tr>
	<td class="BlackBordMiddle BlackBordComment">
		<%= Replace(apstrCommentHonbu, vbCrLf, "<br>")%>
	</td>
</tr>
<%End If%>
<%If apstrCommentTenpo <> "" Then%>
<tr>
	<td class="BlackBordMiddle BlackBordCommentHeader">
		◎<%= apstrTenpoName%>からのコメント
	</td>
</tr>
<tr>
	<td class="BlackBordMiddle BlackBordComment">
		<%= Replace(apstrCommentTenpo, vbCrLf, "<br>")%>
	</td>
</tr>
<%End If%>
<%If (apstrCommentHonbu = "") And (apstrCommentTenpo = "") Then%>
<tr style="height:50px;">
	<td class="BlackBordMiddle">
	</td>
</tr>
<%End If%>
<tr>
	<td class="BlackBordBottom">
	</td>
</tr>
</table>
-->



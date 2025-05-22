<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_Ajax_CommentRegist.asp
'*  機能概要	: 小口現金ポータルのコメント登録処理を行う
'*  備考		:
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 15.8.28 コメント入力改修 by 末永
'*				: Rev 25.5.21 V2A9-1236 売上管理　カレンダーのコメント入力が後日消えてしまう (help-13854) by 廣瀬
'************************************************************************
%>
<!-- Rev 15.8.28 meisai_Ajax_CommentRegist.asp -->
<%
	
	Const STR_LOG_KIGYO_CODE = "36321525" '調査ログ出力対象企業CD

	Dim objBASP
	
	'引継値格納変数
	Dim aplngLogonKigyoCd	'ログオン企業CD
	Dim apstrLogonKigyoType	'ログオン企業種別
	Dim apstrLogonUserId	'ログオンユーザID
	Dim aplngSelKigyoCd     '選択企業CD
	Dim apintTenpoIndex		'店舗インデックス
	Dim apstrFcMode			'FCモード
	Dim apstrTargetDate		'対象日
	Dim apintHonbuFlag		'本部フラグ
	Dim apstrRegistComment	'登録コメント
	Dim apblnExistComment	'ｺﾒﾝﾄ存在ﾁｪｯｸ
	Dim apstrPortal_SessionID
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If

	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	aplngLogonKigyoCd   = CLng(Trim(CStr(Request("hidLogonKigyoCd"))))
	apstrLogonKigyoType = Trim(CStr(Request("hidLogonKigyoType")))
	apstrLogonUserId    = Trim(CStr(Request("hidLogonUserId")))
	aplngSelKigyoCd     = CLng(Trim(CStr(Request("hidSelKigyoCd"))))
	apintTenpoIndex     = CInt(Trim(CStr(Request("hidTenpoIndex"))))
	apstrFcMode         = Trim(CStr(Request("hidFcMode")))
	apstrTargetDate     = Trim(CStr(Request("hidTargetDay")))
	apintHonbuFlag      = CInt(Trim(CStr(Request("hidHonbuFlag"))))
	apstrRegistComment  = objBASP.Base64(Trim(CStr(Request("hidComment"))), 5)
	
	apstrPortal_SessionID = Trim(CStr(Session("PROCID")))
	Set objBASP = Nothing
	'コメント内の改行コードを処理
	apstrRegistComment = Replace(apstrRegistComment, vbCrLf, "' + char(13) + char(10) +'")
	apstrRegistComment = Replace(apstrRegistComment, vbCr, "' + char(13) + char(10) + '")
	apstrRegistComment = Replace(apstrRegistComment, vbLf, "' + char(13) + char(10) +'")
	
	'DB接続
	If cfConnectDatabase = False Then
		Response.End()
	End If
	
	'--------------------------------------------------------
	' 登録or更新処理実行
	'--------------------------------------------------------
	If Not afDataRegist() Then
		Call cfCloseDatabase
		Response.End()
	End If
	
	'コメントチェック
	If Not afChkCommentRegist() Then
		Call cfCloseDatabase
		Response.End()
	End If
			
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成(実際はしない)
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>	
success
<% If apblnExistComment Then %>
	check
<% End If %>

<%
Function afDataRegist()
'************************************************************************
'*  関数名		: Function afDataRegist() 
'*  機能概要	: データの登録、更新処理を行なう
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev 12.10.16 新規作成  by 井上
'*				: Rev 25.5.21 V2A9-1236 売上管理　カレンダーのコメント入力が後日消えてしまう (help-13854) by 廣瀬
'************************************************************************
Dim xSql
Dim xRecCnt
Dim xTempCnt
Dim xTempTbl()

'エラー時も次のステップへ進む
On Error Resume Next

	afDataRegist = False
	
	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "  FROM A_日別ｺﾒﾝﾄF WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apintTenpoIndex)
	xSql = xSql & "       ) WK_選択店舗"
	xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = WK_選択店舗.企業CD"
	xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = WK_選択店舗.店舗CD"
	xSql = xSql & " WHERE A_日別ｺﾒﾝﾄF.売上日 = '" & apstrTargetDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentRegist.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)	
			Exit Function
		Case SQL_DATA_NONE
			'登録処理
			xSql = ""
			xSql = xSql & "INSERT INTO A_日別ｺﾒﾝﾄF"
			xSql = xSql & "     ( 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 売上日"
			xSql = xSql & "     , 本部ｺﾒﾝﾄ"
			xSql = xSql & "     , 本部更新ﾕｰｻﾞID"
			xSql = xSql & "     , 本部更新日付"
			xSql = xSql & "     , 店舗ｺﾒﾝﾄ"
			xSql = xSql & "     , 店舗更新ﾕｰｻﾞID"
			xSql = xSql & "     , 店舗更新日付"
			xSql = xSql & "     ) "
			xSql = xSql & "SELECT 企業CD"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , '" & apstrTargetDate & "'"
			If apintHonbuFlag = 1 Then
				xSql = xSql & "     , '" & apstrRegistComment & "'"
				xSql = xSql & "     , '" & apstrLogonUserId & "'"
				xSql = xSql & "     , '" & cfSetDatetime() & "'"
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
			Else
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , NULL"
				xSql = xSql & "     , '" & apstrRegistComment & "'"
				xSql = xSql & "     , '" & apstrLogonUserId & "'"
				xSql = xSql & "     , '" & cfSetDatetime() & "'"
			End If
			xSql = xSql & "  FROM (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apintTenpoIndex)
			xSql = xSql & "       ) WK_選択店舗"
		Case SQL_SUCCESS
			'更新処理
			xSql = ""
			xSql = xSql & "UPDATE A_日別ｺﾒﾝﾄF"
			If apintHonbuFlag = 1 Then
				xSql = xSql & "   SET A_日別ｺﾒﾝﾄF.本部ｺﾒﾝﾄ = '" & apstrRegistComment & "'"
				xSql = xSql & "     , A_日別ｺﾒﾝﾄF.本部更新ﾕｰｻﾞID = '" & apstrLogonUserId & "'"
				xSql = xSql & "     , A_日別ｺﾒﾝﾄF.本部更新日付 = '" & cfSetDatetime() & "'"
			Else
				xSql = xSql & "   SET A_日別ｺﾒﾝﾄF.店舗ｺﾒﾝﾄ = '" & apstrRegistComment & "'"
				xSql = xSql & "     , A_日別ｺﾒﾝﾄF.店舗更新ﾕｰｻﾞID = '" & apstrLogonUserId & "'"
				xSql = xSql & "     , A_日別ｺﾒﾝﾄF.店舗更新日付 = '" & cfSetDatetime() & "'"
			End If
			xSql = xSql & "  FROM A_日別ｺﾒﾝﾄF WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (" & cfGetSelectedTenpoSql(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, aplngSelKigyoCd, apintTenpoIndex)
			xSql = xSql & "       ) WK_選択店舗"
			xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = WK_選択店舗.企業CD"
			xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = WK_選択店舗.店舗CD"
			xSql = xSql & " WHERE A_日別ｺﾒﾝﾄF.売上日 = '" & apstrTargetDate & "'"
	End Select

	'SQL実行
	objConn.EXECUTE xSql, xRecCnt

	'調査ログ 
	If apstrLogonKigyoCd = STR_LOG_KIGYO_CODE Then
				Call csOutputLogTxt("調査用ログ", "(meisai_Ajax_CommentRegist.asp):【SQL】" & xSql, "Debug","tff000")
	End IF

	If err <> 0 Then
		Call csOutputLogTxt(err.number, "(meisai_Ajax_CommentRegist.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPortal_SessionID)
		Exit Function
	End If

	afDataRegist = True
	
End Function

Function afChkCommentRegist()
'************************************************************************
'*  ファイル名	: afChkCommentRegist.asp
'*  機能概要	: コメント有無のチェックを行う
'*  備考		:
'*  更新履歴	: Rev 15.8.28 コメント入力改修 by 末永
'************************************************************************

	Dim xSql 
	Dim xParameterList
	Dim xRcdCnt
	Dim xTemp

	afChkCommentRegist = False

	Set xParameterList = New ParameterList

	xSql = " SELECT"
	xSql = xSql & " 本部ｺﾒﾝﾄ"
	xSql = xSql & ",店舗ｺﾒﾝﾄ"
	xSql = xSql & "  FROM A_日別ｺﾒﾝﾄF"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (" & cfGetSelectedTenpoSubQuery_Param(apstrFcMode, aplngLogonKigyoCd, apstrLogonUserId, 9, "", 0, apintTenpoIndex, xParameterList)
	xSql = xSql & "       ) WK_店舗"
	xSql = xSql & "    ON A_日別ｺﾒﾝﾄF.企業CD = WK_店舗.企業CD"
	xSql = xSql & "   AND A_日別ｺﾒﾝﾄF.店舗CD = WK_店舗.店舗CD"
	If Trim(Session("wk_ComType")) = CON_TENPO Then
		xSql = xSql & " WHERE A_日別ｺﾒﾝﾄF.店舗CD = ?"
		Call xParameterList.AddNumeric(Session("wk_BrcCd"),4,0)   'ﾛｸﾞｲﾝ店舗CD
	Else
		xSql = xSql & " WHERE WK_店舗.表示順 = ?"
		Call xParameterList.AddNumeric(apintTenpoIndex,4,0)   '選択店舗CD
	End If
	xSql = xSql & " AND (ISNULL(本部ｺﾒﾝﾄ,'') <> '' OR ISNULL(店舗ｺﾒﾝﾄ,'') <> '')"
	xSql = xSql & " AND 売上日 = ?"
	Call xParameterList.AddVarchar(apstrTargetDate,10)	'売上日

	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "(meisai_Ajax_Calendar.asp)","tff000", false)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apblnExistComment = False
	Case SQL_SUCCESS
		apblnExistComment = True
	End Select
		
	Set xParameterList = Nothing

	
	afChkCommentRegist = True

End Function	
%>


<% Option Explicit %>
<% Response.Buffer = True %>
<%
'************************************************************************
'*  ファイル名  : userlogincheck.asp
'*  機能概要    : 管理者によるユーザログイン情報のチェックを行う
'*  備考        : 
'*  更新履歴    : 2009/08/28 Rev 9.8.28 新規作成 by Seike
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!-- #include file="include/db.inc" -->
<%
	'エラーメッセージ
	Const ErrMsg      = "データベースエラー(管理者に問い合わせてください)"
    Const LogonErrMsg = "企業コード・会員様コードのいずれかが間違っている為、ログオンに失敗しました。<br>ログオンし直してください。"
	Const ASPITErrMsg = "ASPIT管理者でのユーザログオンは禁止されています。<br>ログオンし直してください。"
	
	'■変数宣言
	' SQL関連
    Dim strSQL          ' SQL文設定エリア
    Dim strResult()		' SQL実行結果
    Dim strCnt			' SQL実行件数
	' 前画面からの引数
    Dim varlngKigyoCD   ' ログイン者企業コード
    Dim varstrUserID    ' ログイン者ユーザID
    Dim varintJob       ' 処理判定フラグ(1:ログイン、2:ログオフ)
	' ユーザー情報
	Dim strKigyoNM		' 企業名称
	Dim strTenpoCD		' 店舗コード
	Dim strTenpoNM		' 店舗名称
	Dim strKbn			' 利用者区分
	Dim strIPAddress	' IPアドレス
	Dim	strUserName		' ﾕｰｻﾞ名

    ' 引数取得
    varlngKigyoCD  = Request("KigyoCD")
    varstrUserID   = Request("UserID")
    varintJob      = Request("job")
	
	' セッション・アプリケーション変数セット
	Session("MenuId") = ""
	
    ' 処理フラグで処理分岐
    Select Case varintJob
		Case 1	' ★ログインチェック

			'企業CDが数字以外のとき
			if IsNumeric(varlngKigyoCD)=false then
				Response.Redirect "userlogin.asp?hidErrMsg=" & Server.URLEncode(LogonErrMsg)
			end if

			'データベース接続
			Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL	
			If Not cfConnectDatabase() Then
				Call csOutputLogTxt(Err.Number, "userlogincheck.asp:" & Err.Description, "Error","portal")
					Response.Redirect "userlogin.asp?hidErrMsg=" & Server.URLEncode(ErrMsg)
			End If
			
			
			'◆ログイン情報チェック
			strSQL = ""
			strSQL = strSQL & "SELECT ISNULL(企業名称, ' ')"
			strSQL = strSQL & "     , 店舗CD"
			strSQL = strSQL & "     , ISNULL(店舗名称, ' ')"
			strSQL = strSQL & "     , 利用者区分"
			strSQL = strSQL & "     , ISNULL(ﾊﾟｽﾜｰﾄﾞ, ' ')"
			strSQL = strSQL & "     , ISNULL(IPｱﾄﾞﾚｽ, ' ')"
			strSQL = strSQL & "     , ISNULL(ﾕｰｻﾞ名, ' ')"
			strSQL = strSQL & "     , 利用者区分 "
			strSQL = strSQL & "  FROM M_ユーザ"
			strSQL = strSQL & " WHERE 企業CD = " & varlngKigyoCD
			strSQL = strSQL & "   AND ﾕｰｻﾞID = '" & varstrUserID & "'"
			'SQL実行
			Select Case cfMkArraySearchData(strSQL, strCnt, strResult, False)
				Case SQL_NG			'☆SQLエラー
					Call csOutputLogTxt(Err.Number, "userlogincheck.asp:" & Err.Description & "【SQL】" & strSQL, "Error","portal")
					Call cfCloseDatabase
					Response.Redirect "userlogin.asp?hidErrMsg=" & Server.URLEncode(ErrMsg)
				
				Case SQL_DATA_NONE	'☆取得データなし(チェックNG)
					Call cfCloseDatabase
					Response.Redirect "userlogin.asp?hidErrMsg=" & Server.URLEncode(LogonErrMsg)
				
				Case SQL_SUCCESS	'☆取得成功
				
				'ASPITユーザでのログオンは不可
				if Trim(strResult(7, 0)) = 1 then
					Call cfCloseDatabase
					Response.Redirect "userlogin.asp?hidErrMsg=" & Server.URLEncode(ASPITErrMsg)
				end if
					strKigyoNM   = Trim(strResult(0, 0))
					strTenpoCD   = Trim(strResult(1, 0))
					strTenpoNM   = Trim(strResult(2, 0))
					strKbn       = Trim(strResult(3, 0))
					strIPAddress = Trim(strResult(5, 0))
					strUserName  = Trim(strResult(6, 0))
			End Select
						
			'◆管理者セッション変数セット
			Session("Admin_ComCD")    = Session("ComCD")
			Session("Admin_LogonID")  = Session("LogonID")
			Session("Admin_BrcCD")    = Session("BrcCD")
			Session("Admin_ComName")  = Session("ComName")
            Session("Admin_BrcName")  = Session("BrcName")
			Session("Admin_ComType")  = Session("ComType")
            Session("Admin_DB_TYPE")  = Session("DB_TYPE")
			Session("Admin_MenuType") = Session("MenuType")
			Session("Admin_UserName") = Session("UserName")
			
			'◆セッション変数セット
			Session("ComCD")    = clng(varlngKigyoCD)
			Session("LogonID")  = varstrUserID
			Session("BrcCD")    = strTenpoCD
			Session("ComName")  = strKigyoNM
            Session("BrcName")  = strTenpoNM
			Session("ComType")  = CInt(strKbn)
            Session("DB_TYPE")  = "SQLserver"
			Session("UserName") = strUserName

            'ログオン情報テーブルのセッション値を更新
            If Not cfUpdateSessionValues(objConn) Then
                Call cfCloseDatabase
                Response.Redirect "userlogin.asp?hidErrMsg=" & Server.URLEncode(ErrMsg)
            End If

'個別ﾒﾆｭー利用ﾕｰｻﾞもポータル利用 by oba
'			'◆メニュー検索
'			strSQL = ""
'			strSQL = strSQL & " SELECT 備考 "
'			strSQL = strSQL & " FROM M_個別メニュー"
'			strSQL = strSQL & " WHERE (企業CD = " & Session("ComCD") & " and ユーザID = '" & Session("LogonID") & "' )"
'			strSQL = strSQL & " OR (企業CD = " & Session("ComCD") & " and ユーザID = '0')"
'			
'			Select Case cfMkArraySearchData(strSQL, strCnt, strResult, False)
'				Case SQL_NG			'☆SQLエラー
'					Call csOutputLogTxt(Err.Number, "userlogincheck.asp:" & Err.Description & "【SQL】" & strSQL, "Error","portal")
'					Call cfCloseDatabase
'					Response.Redirect "userlogin.asp?hidErrMsg=" & ErrMsg
'				
'				Case SQL_DATA_NONE	'☆取得データなし
'					Session("MenuType")=0
'									
'				Case SQL_SUCCESS	'☆取得成功
'				Session("MenuType")=1
'				'Response.Redirect "../food/menu/default.asp"
'			End Select
			
			'データベース接続解除
			Call cfCloseDatabase
			
			'画面遷移
			If CStr(Session("ReturnURL")) <> "" Then
				Response.Redirect Session("ReturnURL")
			Else
				If Application("portal") <> "" Then
					Response.Redirect Application("portal")
				End If
			End If
			
		Case 2	' ★戻る処理
			If CStr(Session("ReturnURL")) <> "" Then
				Response.Redirect Session("ReturnURL")
			Else
				If Application("portal") <> "" Then
					Response.Redirect Application("portal")
				End If
			End If
    End Select
%>

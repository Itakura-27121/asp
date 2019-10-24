<% Option Explicit %>
<% Response.Buffer = True %>
<%
'************************************************************************
'*  ファイル名　  : logincheckSSO.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ログイン情報のチェックを行う
'*  備考　　　　　: 
'*  更新履歴　　　: 2014/08/01 Rev 14.8.1 新規作成  by 鶴田
'*                : Rev 15.6.22 デバイス判定対応 by 樋野
'*                : Rev 16.12.02 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!-- #include file="include/db.inc" -->
<!--#INCLUDE virtual="/urlcheck/urlcheck.asp"-->        <% 'ログインユーザチェック用(IISサイトごとに設定が必要) %>
<!--#INCLUDE FILE="login_deviceTypeSetter.asp"-->
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_core.asp"-->
<!--#INCLUDE FILE="../food/common_t/vbs_const.asp"-->
<!--#INCLUDE FILE="../food/common_t/vbs_vbscript_sub.asp"-->    <% 'VBScript標準関数ファイル（cfGetBrowserNameなど） %>
<%
	'エラーメッセージ
	Const ErrMsg      = "データベースエラー(管理者に問い合わせてください)"
    Const LogonErrMsg = "企業コード・会員様コード・パスワードのいずれかが間違っている為、ログオンに失敗しました。<br>ログオンし直してください。"
	Const IPErrMsg    = "ご使用の端末からのログインは認められておりません。管理者にご確認ください。"
	
	'■変数宣言
	Dim WshNetwork
	' SQL関連
    Dim strSQL          ' SQL文設定エリア
    Dim strResult()		' SQL実行結果
    Dim strCnt			' SQL実行件数
	' 前画面からの引数
'    Dim varlngKigyoCD   ' ログイン者企業コード
'    Dim varstrUserID    ' ログイン者ユーザID
'    Dim varstrPassword	' 入力されたパスワード
    Dim varintJob       ' 処理判定フラグ(1:ログイン、2:ログオフ)

    Dim varstrCCODE     '顧客コード
    Dim varstrSCODE     '店舗コード
    Dim strMessage
    Dim intLpCount

	' ユーザー情報
    Dim lngKigyoCD   ' ログイン者企業コード
    Dim strUserID    ' ログイン者ユーザID
	Dim strKigyoNM		' 企業名称
	Dim strTenpoCD		' 店舗コード
	Dim strTenpoNM		' 店舗名称
	Dim strKbn			' 利用者区分
	Dim strPassword		' パスワード
	Dim strIPAddress	' IPアドレス
	Dim strUserName     ' ﾕｰｻﾞ名
	Dim strPdfOutKbn	'帳票出力方法
	Dim strClientCertificate
	
    SESSION("PROCID") = "logincheckSSO"
    If agblnDebugMode Then
        agstrLogName = SESSION("PROCID") & "_DebugMode"
    Else
        agstrLogName = SESSION("PROCID")
    End If

    ' 引数取得
'    varlngKigyoCD  = Request("KigyoCD")
'    varstrUserID   = Request("UserID")
'    varstrPassword = Trim(Request("Password"))
    varstrCCODE    = Request("CCODE")
    varstrSCODE    = Request("SCODE")
    varintJob      = Request("job")
    lngKigyoCD     = -1
    strUserID      = ""
    strTenpoCD     = -1
	
	' セッション・アプリケーション変数セット
	Session("MenuId") = ""
	
	On error Resume next
	varintJob="1"                               '2014/08/19 Add ログインモード固定
    ' 処理フラグで処理分岐
    Select Case varintJob
		Case 1	' ★ログインチェック
			
			'管理者でユーザログオンしていた場合、退避中の管理者情報をクリアする
			If Trim(Session("Admin_ComCD")) <> "" Then
				Session("Admin_ComCD")    = ""
				Session("Admin_LogonID")  = ""
				Session("Admin_BrcCD")    = ""
				Session("Admin_ComName")  = ""
				Session("Admin_BrcName")  = ""
				Session("Admin_ComType")  = ""
				Session("Admin_DB_TYPE")  = ""
				Session("Admin_MenuType") = ""
				Session("Admin_UserName") = ""
			End If
			
			'データベース接続
			Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL	
			If Not cfConnectDatabase() Then
				Call csOutputLogTxt(Err.Number, "logincheck.asp:" & Err.Description, "Error","portal")
				Session("ErrMsg") = ErrMsg
				Response.Redirect "login.asp"
			End If
			
			'◆メンテナンスチェック
			strSQL = ""
			strSQL = strSQL & "SELECT ﾒｯｾｰｼﾞ"
			strSQL = strSQL & "  FROM M_ﾒﾝﾃﾅﾝｽﾒｯｾｰｼﾞ"
			strSQL = strSQL & " WHERE 使用ﾌﾗｸﾞ = 1"
			strSQL = strSQL & " ORDER BY"
			strSQL = strSQL & "       行番号"
			'SQL実行
			Select Case cfMkArraySearchData(strSQL, strCnt, strResult, False)
				Case SQL_NG			'☆エラー
				    Call csOutputLogTxt(Err.Number, "logincheck.asp:" & Err.Description & "【SQL】" & strSQL, "Error","portal")
					Call cfCloseDatabase
					Session("ErrMsg") = ErrMsg
					Response.Redirect "login.asp"
					
				    
				Case SQL_SUCCESS	'☆取得成功(メンテナンス中)
					'login.aspでメンテナンスメッセージ表示
					strMessage = ""
                    For intLpCount = 0 To strCnt - 1
                        strMessage = strMessage & strResult(0,intLpCount) & "<br>"
                    Next		
					Session("ErrMsg") = strMessage
					Response.Redirect "login.asp"
					
				Case SQL_DATA_NONE	'☆取得データなし(通常時)
			End Select
			
			'◆ログイン情報チェック
			strSQL = ""
			strSQL = strSQL & "SELECT ISNULL(企業名称, ' ')"
			strSQL = strSQL & "     , 店舗CD"
			strSQL = strSQL & "     , ISNULL(店舗名称, ' ')"
			strSQL = strSQL & "     , 利用者区分"
			strSQL = strSQL & "     , ISNULL(ﾊﾟｽﾜｰﾄﾞ, ' ')"
			strSQL = strSQL & "     , ISNULL(IPｱﾄﾞﾚｽ, ' ')"
			strSQL = strSQL & "     , ISNULL(ﾕｰｻﾞ名, ' ')"
			strSQL = strSQL & "     , ISNULL(M_帳票出力特殊企業.企業CD,0)"
			strSQL = strSQL & "     , ISNULL(urlcheck, '')"
			strSQL = strSQL & "     , ISNULL(M_ユーザ.企業CD, 0)"
			strSQL = strSQL & "     , ISNULL(ﾕｰｻﾞID, '')"
			strSQL = strSQL & "  FROM M_ユーザ"
			strSQL = strSQL & "  LEFT JOIN M_帳票出力特殊企業 ON M_ユーザ.利用者区分=M_帳票出力特殊企業.企業区分 AND M_ユーザ.企業CD=M_帳票出力特殊企業.企業CD"
			strSQL = strSQL & " WHERE M_ユーザ.CXDネクストSSO使用区分 = 0" 
			strSQL = strSQL & "   AND M_ユーザ.CXDネクスト顧客CD = '" & varstrCCODE & "'"
			strSQL = strSQL & "   AND M_ユーザ.CXDネクスト店舗CD = '" & varstrSCODE & "'"
			'SQL実行
			Select Case cfMkArraySearchData(strSQL, strCnt, strResult, False)
				Case SQL_NG			'☆SQLエラー
                    Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
					Call csOutputLogTxt(Err.Number, "logincheck.asp:" & Err.Description & "【SQL】" & strSQL, "Error","portal")
					Call cfCloseDatabase
					Session("ErrMsg") = ErrMsg
					Response.Redirect "login.asp"
				
				Case SQL_DATA_NONE	'☆取得データなし(チェックNG)
                    Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
					Call cfCloseDatabase
					Session("ErrMsg") = "CXD NEXTシステムより取得した顧客コード・店舗コードに該当する<br>ユーザー情報が、アスピットシステム側に存在しません。<br>画面から直接ログイン操作を行ってください。"
					Response.Redirect "login.asp"
				
				Case SQL_SUCCESS	'☆取得成功
					if strCnt > 1 Then
                        Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
						Session("ErrMsg") = "CXD NEXTより取得した顧客コード・店舗コードに該当するユーザー情報が<br>アスピットシステム側に複数存在するため利用者を特定できません。<br>画面から直接ログイン操作を行ってください。"
						Response.Redirect "login.asp"
					End If
					strKigyoNM   = Trim(strResult(0, 0))
					strTenpoCD   = Trim(strResult(1, 0))
					strTenpoNM   = Trim(strResult(2, 0))
					strKbn       = Trim(strResult(3, 0))
					strPassword  = Trim(strResult(4, 0))
					strIPAddress = Trim(strResult(5, 0))
					strUserName  = Trim(strResult(6, 0))
					strPdfOutKbn = Trim(strResult(7, 0))
					'専用URLログインチェック追加(IISは別サイトにする必要あり)					
					if CHK_URL<>Trim(strResult(8, 0)) then
                        Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
						Session("ErrMsg") = "このURLよりログインすることはできません。専用のURLよりログインしてください。"
						Response.Redirect "login.asp"
					end if
                    lngKigyoCD   = Trim(strResult(9, 0))    ' ログイン者企業コード
                    strUserID    = Trim(strResult(10, 0))    ' ログイン者ユーザID
			End Select
			
			'◆パスワードチェック
		'	If varstrPassword <> strPassword Then
		'		'チェックNG
		'		Call cfCloseDatabase
		'		Session("ErrMsg") = LogonErrMsg
		'		Response.Redirect "login.asp"
		'	End If
			
			'◆IPアドレスチェック
			If Trim(strIPAddress) <> "" Then
				'IPアドレスが設定されている場合のみチェックする
				If (strIPAddress <> Request.ServerVariables("HTTP_X_FORWARDED_FOR")) _
						And (strIPAddress <> Request.ServerVariables("REMOTE_ADDR")) Then
					'チェックNG
                    Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
					Call cfCloseDatabase
					Session("ErrMsg") = IPErrMsg
					Response.Redirect "login.asp"
				End If
			End If
			
			'◆セッション変数セット
'			Session("ComCD")    = clng(varlngKigyoCD)
'			Session("LogonID")  = varstrUserID
			Session("ComCD")    = clng(lngKigyoCD)
			Session("LogonID")  = strUserID
			Session("ComName")  = strKigyoNM
			Session("BrcCD")    = strTenpoCD
            Session("BrcName")  = strTenpoNM
			Session("ComType")  = CInt(strKbn)
            Session("DB_TYPE")  = "SQLserver"
			Session("MenuType") = "0"
			Session("UserName") = strUserName
			Session("OutPdfKbn") = strPdfOutKbn
			Session("SSOLogonID") = ""

            'デバイス定数をセッションに設定
            Call afSetSessionDeviceType

			'調査用
			if CHK_URL<>"" then
				if instr(Request.ClientCertificate("SUBJECTCN"),"ASPIT")=0 then
                    Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
					Call csOutputLogTxt(0, "SUBJECTCN：" & Request.ClientCertificate("SUBJECTCN"), "Error","SUBJECTCN_ERR")
					Session("ErrMsg") = "正しい証明証がインストールされていません。証明書をご確認ください。"
					Response.Redirect "login.asp"
				else
				end if
			end if
			
			'◆WZ_操作監視履歴登録
			'一度ワークをキー値で削除
			strSQL = ""
			strSQL = strSQL & "DELETE "
			strSQL = strSQL & "  FROM WZ_操作監視履歴"
			strSQL = strSQL & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
			strSQL = strSQL & "   AND 作成日時  = REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
			'SQL実行
			If Not cfExecSql(strSQL) Then
                Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
				Call csOutputLogTxt(Err.Number, "logincheck.asp:" & Err.Description & "【SQL】" & strSQL, "Error","portal")
				Call cfCloseDatabase
				Session("ErrMsg") = ErrMsg
				Response.Redirect "login.asp"
			End If
			
			'登録SQL作成
			Set WshNetwork = CreateObject("WScript.Network")
			strSQL = ""
			strSQL = strSQL & "INSERT INTO WZ_操作監視履歴 ("
			strSQL = strSQL & "       SESSIONID"
			strSQL = strSQL & "     , 作成日時"
			strSQL = strSQL & "     , 検索完了"
			strSQL = strSQL & "     , 企業CD"
			strSQL = strSQL & "     , 店舗CD"
			strSQL = strSQL & "     , ProgramId"
			strSQL = strSQL & "     , ﾕｰｻﾞID"
			strSQL = strSQL & "     , GrobalIP"
			strSQL = strSQL & ") VALUES ("
			strSQL = strSQL & "       '" & SESSION.SessionID & "'"
			strSQL = strSQL & "     , REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
			strSQL = strSQL & "     , REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
			strSQL = strSQL & "     ,  " & Session("ComCD")
			If CStr(Session("ComType")) = "1" Then
				'管理者の場合、店舗CDは0とする
				strSQL = strSQL & "     ,  0"
			Else
				strSQL = strSQL & "     ,  " & Session("BrcCD")
			End If
			strSQL = strSQL & "     , '" & WshNetwork.ComputerName & "'"
			strSQL = strSQL & "     , '" & Session("LogonID") & "'"
			strSQL = strSQL & "     , '" & Request.ServerVariables("REMOTE_ADDR") & "'"
			strSQL = strSQL & ")"
			Set WshNetwork = Nothing
			'SQL実行
			If Not cfExecSql(strSQL) Then
                Call asInsertL_LogonFailureRireki(lngKigyoCD, strUserID, strTenpoCD)
				Call csOutputLogTxt(Err.Number, "logincheck.asp:" & Err.Description & "【SQL】" & strSQL, "Error","portal")
				Call cfCloseDatabase
				Session("ErrMsg") = ErrMsg
				Response.Redirect "login.asp"
			End If
			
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
			
		Case 2	' ★ログオフ処理       '2014/08/19 Add ログインでモード固定のため以下の処理は動かない
			
			'セッション変数クリア
			Session("ComCD") = ""
			Session("LogonID") = ""
			Session("ErrMsg") = ""
			Session("SSOLogonID") = ""

			'画面遷移
			Response.Redirect Application("TopPage")
			
		Case 3	                        '2014/08/19 Add ログインでモード固定のため以下の処理は動かない
		
			Session("ComCD") = ""
			Session("LogonID") = ""
			Session("ErrMsg") = ""
			Session("SSOLogonID") = ""

			Session("Admin_ComCD")=""
			Session("Admin_LogonID") =""
			Session("Admin_BrcCD") =""
			Session("Admin_ComName") =""
			Session("Admin_BrcName") =""
			Session("Admin_ComType") =""
			Session("Admin_DB_TYPE") =""
			Session("Admin_MenuType") =""
			Session("Admin_UserName") =""	
			
			if trim(request("ReturnUrl"))="" then
				Response.Redirect "login.asp"
			else
				Response.Redirect trim(request("ReturnUrl"))
			end if		
		Case 4                          '2014/08/19 Add ログインでモード固定のため以下の処理は動かない
			Response.Redirect "default.asp"
			
    End Select

Sub asInsertL_LogonFailureRireki(ByVal vKigyoCode, ByVal UserID, ByVal vTenpoCode)
'************************************************************************
'*  関数名      : Sub asInsertL_LogonFailureRireki
'*  機能概要    : [L_ログオン失敗履歴]登録処理
'*  引数        : vKigyoCode : 企業コード
'*              : UserID     : ユーザID
'*              : vTenpoCode : 店舗コード
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 16.12.02 No.16_058 ログオン履歴情報の改修  by 力久
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim objWshNetwork
    
    Set xParameterList = New ParameterList    
    'SQL文(INSERT)
    xSql = ""
    xSql = xSql & "INSERT INTO [L_ログオン失敗履歴] "
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[作成日時]"
    xSql = xSql & ",[企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[CXDネクスト顧客CD]"
    xSql = xSql & ",[CXDネクスト店舗CD]"
    xSql = xSql & ",[ProgramID]"
    xSql = xSql & ",[ﾕｰｻﾞID]"
    xSql = xSql & ",[GrobalIP]"
    xSql = xSql & ") VALUES "
    xSql = xSql & "(?"
    xSql = xSql & ",REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ",?"
    xSql = xSql & ")"
    Set objWshNetwork = CreateObject("WScript.Network")
    Call xParameterList.AddVarchar(SESSION.SessionID, 20)                           'SESSIONID:Varchar(20)
    Call xParameterList.AddNumeric(vKigyoCode, 8, 0)                                '企業CD:numeric(8,0)
    Call xParameterList.AddNumeric(vTenpoCode, 4, 0)                                '店舗CD:numeric(4,0)
    Call xParameterList.AddVarchar(varstrCCODE, 7)                                  'CXDネクスト顧客CD:Varchar(7)
    Call xParameterList.AddVarchar(varstrSCODE, 4)                                  'CXDネクスト店舗CD:Varchar(4)
    Call xParameterList.AddVarchar(objWshNetwork.ComputerName, 15)                  'ProgramID:varchar(15)
    Call xParameterList.AddVarchar(UserID, 50)                                      'ﾕｰｻﾞID:varchar(50)
    Call xParameterList.AddVarchar(Request.ServerVariables("REMOTE_ADDR"), 20)      'GrobalIP:varchar(20)
    Set objWshNetwork = Nothing
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "asInsertL_LogonFailureRireki(logincheckSSO.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Sub
    End Select
    Set xParameterList = Nothing
    
End Sub
%>

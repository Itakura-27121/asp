<%@ Language=VBScript %><%Response.Buffer = True%>
<%
'************************************************************************
'*  ファイル名　  : logincheck.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ログインチェック
'*  備考　　　　　: PDA専用ﾛｸﾞｲﾝ画面
'*  更新履歴　	  : 2008/05/07 Rev 8.5.7 新規作成  by tamura
'************************************************************************
%>

<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->

<%

	Const ErrMsg = "企業コード・会員様コード・パスワードのいずれかが<br>間違っている為、ログオンに失敗しました。<br>ログオンし直してください。"
	Const IPErrMsg = "ご使用の端末からのログインは認められておりません。<br>管理者にご確認ください。"
    Const ErrMsg2 = "表示できるメニューがありません。<br>管理者にご確認ください。"
	    
    Dim strSQL              ' SQL文設定エリア
    Dim strError            ' エラー文字列
	Dim strTemp				' SQL実行結果
    Dim strResult()			' SQL実行結果
    Dim strCnt				' SQL実行件数
    
    Dim lngKigyoCD          ' ログイン者企業コード
    Dim strUserID           ' ログイン者ユーザID
    Dim strPassword         ' 入力されたパスワード
    Dim WshNetwork

	call asMain
	
sub asMain
	
	on error resume next
	
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	Set WshNetwork = CreateObject("WScript.Network")
	
    lngKigyoCD = Request("KigyoCD")
    strUserID = Trim(Request("UserID"))
    strPassword = Trim(Request("Password"))
	
	'企業コード数値チェック
    If Not IsNumeric(lngKigyoCD) Then
        Session("ErrMsg") = ErrMsg
        Response.Redirect "login.asp?hidKaizoudoFlg=" & request("hidKaizoudoFlg")
    End If
	
    ' データベース接続
    If Not cfConnectDatabase() Then
		Call asErrHtml(99)
        Response.End
    End If
	
	'ﾛｸﾞｲﾝ者認証（引継項目取得）
	strSQL = " select ﾊﾟｽﾜｰﾄﾞ,店舗CD,企業名称,店舗名称,利用者区分,M_ユーザ.企業CD,M_PDAﾒﾆｭｰ管理.企業CD "
	strSQL = strSQL & " from M_ユーザ left join M_PDAﾒﾆｭｰ管理 "
	strSQL = strSQL & " on M_ユーザ.企業CD = M_PDAﾒﾆｭｰ管理.企業CD "
	strSQL = strSQL & " and M_ユーザ.ﾕｰｻﾞID = M_PDAﾒﾆｭｰ管理.ﾕｰｻﾞID "
	strSQL = strSQL & " where M_ユーザ.企業CD = " & lngKigyoCD
	strSQL = strSQL & " and M_ユーザ.ﾕｰｻﾞID = '" & strUserID & "'"
	strSQL = strSQL & " and M_ユーザ.ﾊﾟｽﾜｰﾄﾞ = '" & strPassword & "'"
	
    select case cfMkArraySearchData(strSQL,strCnt,strResult,false)
    case SQL_NG 
		call csOutputLogTxt(err.number, "asMain(logincheck.asp):" & err.Description & "【SQL】" & strSQL, "Error","pda_portal")
		Call asErrHtml(99)
        Response.End
    case SQL_DATA_NONE
        Call cfCloseDatabase
        Session("ErrMsg") = ErrMsg
        Response.Redirect "login.asp?hidKaizoudoFlg=" & request("hidKaizoudoFlg")
	end select
	
	'メニュー登録チェック
	if isnull(strResult(6,0))=true then
        Call cfCloseDatabase
        Session("ErrMsg") = ErrMsg2
        Response.Redirect "login.asp?hidKaizoudoFlg=" & request("hidKaizoudoFlg")
	end if
	
	'パスワードチェック
	if strPassword <> Trim(strResult(0,0)) then
        Call cfCloseDatabase
        Session("ErrMsg") = ErrMsg
        Response.Redirect "login.asp?hidKaizoudoFlg=" & request("hidKaizoudoFlg")
	end if

	'IPｱﾄﾞﾚｽﾁｪｯｸ
    strSQL = "select IPｱﾄﾞﾚｽ from M_ユーザ"
	strSQL = strSQL & " where 企業CD = " & lngKigyoCD
	strSQL = strSQL & " and ﾕｰｻﾞID = '" & strUserID & "'"
	select case cfGetSearchData(strSQL,strTemp,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asMain(logincheck.asp)" & err.Description & "【SQL】" & strSQL, "Error","pda_portal")
		Call asErrHtml(99)
		Response.End
    case SQL_DATA_NONE
        Call cfCloseDatabase
		Session("ErrMsg") = IPErrMsg
		Response.Redirect "login.asp?hidKaizoudoFlg=" & request("hidKaizoudoFlg")
	case SQL_SUCCESS
		' IPｱﾄﾞﾚｽに値が設定されていない場合はチェックなし
		request.ServerVariables("REMOTE_ADDR")
		If strTemp <> "" And Not IsNull(strTemp) Then
			If strTemp <> Request.ServerVariables("HTTP_X_FORWARDED_FOR") Then
				Call cfCloseDatabase
				Session("ErrMsg") = IPErrMsg
				Response.Redirect "login.asp?hidKaizoudoFlg=" & request("hidKaizoudoFlg")
			End If
		End If
	end select

    'ｱﾌﾟﾘｹｰｼｮﾝ変数の設定
    Application("portal") = "../../pda_portal/default.asp"
    Application("SrvPor") = "aspitq2"
    Application("DBPor") = Application("SrvPor") & ".Aspit.dbo."
    Application("ConnectString") = _
            "Provider=SQLOLEDB.1;User ID=sa;password=sa; Persist Security Info=True;" & _
            "Data Source=" & Application("SrvPor") & ";Initial Catalog=Aspit"
            	
	'引継項目の設定
    Session("ComCD") = CLng(lngKigyoCD)
    Session("LogonID") = strUserID
    Session("BrcCD") = strResult(1,0)
    Session("ComName") = strResult(2,0)
    Session("BrcName") = strResult(3,0)
	Session("ComType") = cint(strResult(4,0))                
    Session("DB_TYPE") = "SQLserver"
    Session("KaizoudoFlg")=Trim(request("hidKaizoudoFlg"))

	'ログオン履歴データ作成
	strSQL = "INSERT INTO WZ_操作監視履歴 "
	strSQL = strSQL & "(SESSIONID,作成日時,検索完了,企業CD,店舗CD,ProgramId,ﾕｰｻﾞID) "
	strSQL = strSQL & " VALUES ("
	strSQL = strSQL & "'" & SESSION.SessionID  & "', "
	strSQL = strSQL & "REPLACE(CONVERT(varchar,GETDATE(),120),'-','/'), "
	strSQL = strSQL & "REPLACE(CONVERT(varchar,GETDATE(),120),'-','/'), "
	strSQL = strSQL & ""  & Session("ComCD")   & ", "
	if Session("ComType") = 1 then		'管理者は店舗CDを0とする
		strSQL = strSQL & "0, "
	else
		strSQL = strSQL & ""  & Session("BrcCD")   & ", "
	end if
	strSQL = strSQL & "'" & WshNetwork.ComputerName & "', "
	strSQL = strSQL & "'" & Session("LogonID") & "') "

	Set WshNetwork = Nothing
	
	objConn.execute strSQL

	if err<>0 then
		call csOutputLogTxt(Err.Number,"asMain(logincheck.asp):" & Err.Description & "【SQL】" & strSQL, "Error", "pda_portal")
		call asErrHtml(99)
		call cfCloseDatabase
		Response.End
	end if	

	call cfCloseDatabase

	Response.Redirect("../food/menu/default.asp")

end sub
%>

<%
sub asErrHtml(xMsgCd)
'************************************************************************
'*  関数名　　: asErrHtml() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: xMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/05/07 Rev 8.5.7 新規作成  by tamura
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case xMsgCd
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<% 
	'スタイルシート設定
	if request("hidKaizoudoFlg")=0 then
%>
	<link rel="StyleSheet" type="text/css" href="<%=PDA_PORTAL_S_STYLESHEET%>">
<% 
	else
%>
	<link rel="StyleSheet" type="text/css" href="<%=PDA_PORTAL_B_STYLESHEET%>">
<%
	end if
%>
<base target="contents">
</head>
<body>
	<table CELLSPACING="0" CELLPADDING="0" align="center" height="60%" width="100%">
	<tr align="center">
		<td  Class="Err" NOWRAP align="center" valign="bottom">
			<%=apstrMsg%>
		</td>
	</tr>
	<tr align="center" height="20px"><td></td></tr>	
	<tr align="center">
		<td NOWRAP align="center" valign="top">
			<input type="button" onclick="frmTop.submit();" value="トップページへ戻る" id="button1" Class="Err_Btn" name="button1">
		</td>
	</tr>
	</table>
	<form action="default.asp" method="POST" name="frmTop" onsubmit="return false" target="_top">
	</form>
</body>
	
</html>
<% 

End sub
%>

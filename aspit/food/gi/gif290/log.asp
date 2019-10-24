<%
'************************************************************************
'*  ファイル名　  : log.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾛｸﾞ出力関数
'*  備考　　　　　:
'*  更新履歴　	  : 2008/02/16 Rev 7.12.10 新規作成 by 山村
'************************************************************************
%>
<%
Sub asInsLogKokyaku(vSysTime,vPtnID,vPtnNm,vDlNm,vAction,vSyori) 
'************************************************************************
'*  関数名      : asInsLogKokyaku()
'*  版数        : 001
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2007/11/30 Rev 7.11.30 新規作成 by 山村
'************************************************************************
Dim xSql

on error resume next

	xSql = "INSERT INTO L_顧客情報操作管理F"
	xSql = xSql & " (SESSIONID,操作日時,ﾊﾟﾀｰﾝID,ProgramID,企業CD,ﾕｰｻﾞID,操作内容,処理内容,ﾊﾟﾀｰﾝ名称,ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ名) "
	xSql = xSql & " VALUES ("
	xSql = xSql & "'" & session.SessionID & "'"
	xSql = xSql & ",'" & vSysTime & "'"
	xSql = xSql & ",'" & vPtnID & "'"
	xSql = xSql & ",'" & Session("PROCID") & "'"
	xSql = xSql & "," & Session("ComCD") 
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & vAction & "'"
	xSql = xSql & ",'" & vSyori & "'"
	xSql = xSql & ",'" & vPtnNm & "'"
	xSql = xSql & ",'" & vDlNm & "')"

	objConn.execute xSql
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asInsLogKokyaku(download.asp):" & err.Description & "【SQL】" & xSql , "Error", apstrPrcID)
		on error goto 0
		exit sub
	end if
	

end sub
%>


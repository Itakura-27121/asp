<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="log.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ﾀﾞｳﾝﾛｰド処理
'*  備考        :
'*  更新履歴    : 2007/12/10 Rev 7.12.10 新規作成 by 山村
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
<title>顧客ダウンロードデータ作成中</title>
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
//-->
</script>
<%
	

Dim aplngKigyoCd				'ﾛｸﾞｲﾝ企業
Dim aplngTenpoCd				'ﾛｸﾞｲﾝ店舗
Dim apstrPrcID					'ﾌﾟﾛｸﾞﾗﾑID
Dim apstrSessionID				'ｾｯｼｮﾝID
Dim apstrSysDateTime			'ｼｽﾃﾑ日付
Dim apintPhase					'ﾌｪｰｽﾞ(1:ﾀﾞｳﾝﾛｰﾄﾞ終了確認,2:ﾀﾞｳﾝﾛｰﾄﾞ)
Dim apintDLTblID				'DLﾃｰﾌﾞﾙID
Dim aplngDLKigyoCd				'ﾀﾞｳﾝﾛｰﾄﾞ企業
Dim aplngDLPatternID			'ﾊﾟﾀｰﾝID
Dim apintRiyoKbn				'利用区分(DLﾃｰﾌﾞﾙより)
Dim apstrUserID					'ﾕｰｻﾞID

Dim agintComType				'利用区分(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR(ﾛｸﾞｲﾝ情報))
Dim agGetPatternTotal			'重複ﾁｪｯｸ用
Dim agGetPatternData()			'重複ﾁｪｯｸ用
Dim agstrDLNm					'ﾀﾞｳﾝﾛｰﾄﾞ名称
Dim agintTukihiKbn				'月日区分

	'メイン処理
	call Main		
	call cfCloseDatabase
		
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'*            : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xWkIdx
Dim xWkNo
Dim xWkKbn
Dim xTempAry()

	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd   = Session("wk_BrcCD")	
	apstrSessionID = session.SessionID							'ｾｯｼｮﾝID
	apstrPrcID	   = Session("PROCID")
	apstrSysDateTime = Request("hidSysDateTime")
	apintPhase = request("hidPhase")
	apintDLTblID = request("hidDLTblID")
	apstrUserID	   = Session("LogonID")							'ﾕｰｻﾞｰID
	aplngDLPatternID = request("hidPatternID")
	apintRiyoKbn = request("hidRiyoKbn")
	agstrDLNm = request("txtDLFileNm")

	agintComType = Session("wk_ComType")
	agintTukihiKbn = request("hidTukihiKbn")
	aplngDLKigyoCd = request("hidDLKigyoCd")

    If IsEmpty(apintPhase) Then
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("顧客実績ダウンロード")
    End If

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if not cfConnectDatabase then
		exit sub
	end if

	select case apintPhase
	case "1"
	case "3"
		'ﾀﾞｳﾝﾛｰﾄﾞ終了確認
		if not (afChkFile()) then exit sub
	case "4"
		'CABファイルのダウンロード
		if not(afFileDL()) then	exit Sub
	case else
	
		if Not(afInsWk()) then exit sub
		if Not(afExeKick()) then exit sub
		if Not(afChkFile()) then exit sub
	end select	
	
end sub

function afInsWk()
'************************************************************************
'*  関数名　　: afInsWk() 
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql
Dim xWhere
Dim xKobetu
Dim xKobetuWhere
Dim xIdx

on error resume next

	afInsWk = false

	if aplngDLPatternID="0" and Request("chkInsert")="1" then
	'ﾊﾟﾀｰﾝ選択でなく、登録ﾁｪｯｸがある場合
		if Not(afInsDLPattern()) then exit function
	end if
	
	'WHERE句作成
	xWhere = ""
	'企業
	select case apstrPrcID
	case "GIF291"
	'FCｼﾞｰ
		xWhere = xWhere & " AND RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &     "+RIGHT('000'+CONVERT(Varchar,店舗CD),4) IN "
		xWhere = xWhere &     "(SELECT"
		xWhere = xWhere &           " RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &           "+RIGHT('000'+CONVERT(Varchar,店舗CD),4) FROM M_店舗"
		if RIGHT(Request("selKigyo"),8)="NOSELECT" then
			xWhere = xWhere & " WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd
		else
			xWhere = xWhere & " WHERE 企業CD=" & Request("selKigyo")
		end if
		xWhere = xWhere &     ")"
	case "GIF292"
	'FCｻﾞｰ
		xWhere = xWhere & " AND RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &     "+RIGHT('000'+CONVERT(Varchar,店舗CD),4) IN "
		xWhere = xWhere &     "(SELECT"
		xWhere = xWhere &           " RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &           "+RIGHT('000'+CONVERT(Varchar,店舗CD),4) FROM M_店舗"
		if RIGHT(Request("selKigyo"),8)="NOSELECT" then
			xWhere = xWhere & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd
			xWhere = xWhere &    " OR 企業CD=" & aplngKigyoCd
		else
			xWhere = xWhere & " WHERE 企業CD=" & Request("selKigyo")
		end if
		xWhere = xWhere & ")"
	case "GIF293"
		xWhere = xWhere & " AND RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &     "+RIGHT('000'+CONVERT(Varchar,店舗CD),4) IN "
		xWhere = xWhere &     "(SELECT"
		xWhere = xWhere &           " RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &           "+RIGHT('000'+CONVERT(Varchar,店舗CD),4) FROM M_SVR担当店舗"
		xWhere = xWhere &     " WHERE ﾛｸﾞｲﾝ企業CD=" & aplngKigyoCd
		xWhere = xWhere &       " AND ﾛｸﾞｲﾝﾕｰｻﾞID='" & apstrUserID & "'"
		xWhere = xWhere &     ")"
	case else
		xWhere = xWhere & " AND 企業CD=" & aplngKigyoCd
	end select
	'業態
	if LEFT(Request("selGyotai"),8)<>"NOSELECT" AND Request("selGyotai")<>"" then
		xWhere = xWhere & " AND 業態CD IN (" & Request("selGyotai") & ")"
	end if
	'地区
	if LEFT(Request("selTiku"),8)<>"NOSELECT" AND Request("selTiku")<>"" then
		xWhere = xWhere & " AND 地区CD IN (" & Request("selTiku") & ")"
	end if
	'店舗
	if LEFT(Request("selTenpo"),8)<>"NOSELECT" AND Request("selTenpo")<>"" then
		xWhere = xWhere & " AND 店舗CD IN (" & Request("selTenpo") & ")"
	else
		if cstr(Session("Wk_ComType"))="4" then
			xWhere = xWhere & " AND 店舗CD = " & aplngTenpoCd
		end if
	end if
	'客層
	if LEFT(Request("selKyakuso"),8)<>"NOSELECT" AND Request("selKyakuso")<>"" then
		xWhere = xWhere & " AND RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &     "+RIGHT('000'+CONVERT(Varchar,店舗CD),4)"
		xWhere = xWhere &     "+RIGHT('0000000'+CONVERT(Varchar,顧客CD),8)"
		xWhere = xWhere &     "+RIGHT('000'+CONVERT(Varchar,客層CD),4) IN "
		xWhere = xWhere &     "(SELECT"
		xWhere = xWhere &           " RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &           "+RIGHT('000'+CONVERT(Varchar,店舗CD),4)"
		xWhere = xWhere &           "+RIGHT('0000000'+CONVERT(Varchar,顧客CD),8)"
		xWhere = xWhere &           "+RIGHT('000'+CONVERT(Varchar,MIN(客層CD)),4) FROM I_顧客客層"
		xWhere = xWhere &     " WHERE 客層CD IN (" & Request("selKyakuso") & ")"
		xWhere = xWhere &     " GROUP BY 企業CD,店舗CD,顧客CD"
		xWhere = xWhere &     ")"
	end if
	if LEFT(Request("selKyakuso"),8)="NOSELECT" then
		xWhere = xWhere & " AND (RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &     "+RIGHT('000'+CONVERT(Varchar,店舗CD),4)"
		xWhere = xWhere &     "+RIGHT('0000000'+CONVERT(Varchar,顧客CD),8)"
		xWhere = xWhere &     "+RIGHT('0000000'+CONVERT(Varchar,客層CD),4) IN "
		xWhere = xWhere &     "(SELECT"
		xWhere = xWhere &           " RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
		xWhere = xWhere &           "+RIGHT('000'+CONVERT(Varchar,店舗CD),4)"
		xWhere = xWhere &           "+RIGHT('0000000'+CONVERT(Varchar,顧客CD),8)"
		xWhere = xWhere &           "+RIGHT('0000000'+CONVERT(Varchar,MIN(客層CD)),4) FROM I_顧客客層"
		xWhere = xWhere &     " GROUP BY 企業CD,店舗CD,顧客CD"
		xWhere = xWhere &     ")"
		xWhere = xWhere &     " OR 客層CD IS NULL)"
	end if
	
	'Rランク
	if Request("selRrankF")<>"" then
		xWhere = xWhere & " AND Rランク>=" & Request("selRrankF")
	end if
	if Request("selRrankT")<>"" then
		xWhere = xWhere & " AND Rランク<=" & Request("selRrankT")
	end if
	'Fランク
	if Request("selFrankF")<>"" then
		xWhere = xWhere & " AND Fランク>=" & Request("selFrankF")
	end if
	if Request("selFrankT")<>"" then
		xWhere = xWhere & " AND Fランク<=" & Request("selFrankT")
	end if
	'Mランク
	if Request("selMrankF")<>"" then
		xWhere = xWhere & " AND Mランク>=" & Request("selMrankF")
	end if
	if Request("selMrankT")<>"" then
		xWhere = xWhere & " AND Mランク<=" & Request("selMrankT")
	end if
	'RFM総合ランク
	if Request("selTotalrankF")<>"" then
		xWhere = xWhere & " AND RFM総合ランク>=" & Request("selTotalrankF")
	end if
	if Request("selTotalrankT")<>"" then
		xWhere = xWhere & " AND RFM総合ランク<=" & Request("selTotalrankT")
	end if
	
	'個別設定
	if LEFT(Request("selKobetsu"),8)<>"NOSELECT" AND Request("selKobetsu")<>"" then
		xKobetu=Split(Request("selKobetsu"),",")
		xKobetuWhere=""
		for xIdx=0 to ubound(xKobetu,1)
			if Trim(xKobetu(xIdx))<>"NOSELECT" then
				xKobetuWhere = xKobetuWhere & " OR 個別分析設定" &  Trim(xKobetu(xIdx)) & "=1"
			end if
		next
		if xKobetuWhere<>"" then
			xWhere = xWhere & " AND (" & MID(xKobetuWhere,4) & ")"
		end if
	end if
	
	'対象期間
	if Request("selDay_S")<>"" then
	'日指定
		xWhere = xWhere & " AND " & Request("hidSearchKey") & " BETWEEN '" & Request("selYear_S") & "/" & Request("selMonth_S") & "/" & Request("selDay_S") & "'"
		xWhere = xWhere &                                         " AND '" & Request("selYear_E") & "/" & Request("selMonth_E") & "/" & Request("selDay_E") & "'"
	else
	'月度指定
		xWhere = xWhere & " AND " & Request("hidSearchKey") & " BETWEEN '" & Request("selYear_S") & "/" & Request("selMonth_S") & "'"
		xWhere = xWhere &                                         " AND '" & Request("selYear_E") & "/" & Request("selMonth_E") & "'"
	end if	
	
	xWhere = "WHERE " & MID(xWhere,5)
	
	call asInsLogKokyaku(apstrSysDateTime,aplngDLPatternID,Request("txtPatternNm"),agstrDLNm,"顧客ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ",replace(xWhere,"'","$"))
	
	'WM_DLﾊﾟﾀｰﾝ削除
	xSql = "DELETE FROM WM_DLﾊﾟﾀｰﾝ WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSysDateTime & "'"
	
	objConn.execute xSql
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWk(download.asp):" & err.Description & "【SQL】" & xSql , "Error", apstrPrcID)
		call asErrorHTML(99)
		exit function
	end if
	
	' "'"をエスケープのため"$"に置換(実行exeで戻す)
	xWhere = replace(xWhere,"'","$")
	
	'WM_DLﾊﾟﾀｰﾝ登録
	xSql = "INSERT INTO WM_DLﾊﾟﾀｰﾝ ("
	xSql = xSql & " SESSIONID "
	xSql = xSql & ",作成日時 "
	xSql = xSql & ",DLﾃｰﾌﾞﾙID "
	xSql = xSql & ",企業CD "
	xSql = xSql & ",店舗CD "
'	xSql = xSql & ",DL管理企業CD "
	xSql = xSql & ",利用区分 "
	xSql = xSql & ",ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ",ﾌｧｲﾙ名称 "
	xSql = xSql & ",出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & ",WHERE文)"
	xSql = xSql & " VALUES ("
	xSql = xSql & apstrSessionID
	xSql = xSql & ",'" & apstrSysDateTime & "'"
	xSql = xSql & "," & apintDLTblID
	xSql = xSql & "," & aplngKigyoCd
	if cint(agintComType)<>4 then
		xSql = xSql & ",0"
	else
		xSql = xSql & "," & aplngTenpoCd
	end if
'	xSql = xSql & "," & aplngDLKigyoCd
	xSql = xSql & "," & apintRiyoKbn
	xSql = xSql & ",'" & request("txtPatternNm") & "'"
	xSql = xSql & ",'" & request("txtDLFileNm") & "'"
	xSql = xSql & "," & request("rdoFormat")
	'where文
	xSql = xSql & ",'" & xWhere & "')"
	
	objConn.execute xSql
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWk(download.asp):" & err.Description & "【SQL】" & xSql , "Error", apstrPrcID)
		call asErrorHTML(99)
		exit function
	end if
		
	afInsWk = true
	
End function
%>

<%
function afInsDLPattern()
'************************************************************************
'*  関数名　　: afInsDLPattern() 
'*  版数　　　: 001
'*  機能概要　: DLﾊﾟﾀｰﾝ登録
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xSql
Dim xMaxID
Dim xTempAry()
Dim xCnt

On error resume next

	afInsDLPattern=false
	
	'ﾊﾟﾀｰﾝ名重複ﾁｪｯｸ
	xSql = "SELECT 企業CD FROM M_DLﾊﾟﾀｰﾝ WHERE 企業CD=" & aplngKigyoCd & " AND ﾊﾟﾀｰﾝ名称='" & Request("txtPatternNm") & "'"
	select case cfMkArraySearchData(xSql,xCnt,xTempAry,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afInsDLPattern(download.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	case SQL_SUCCESS
	'重複有
		call asErrorHTML(4)
		exit function
	end select
	
	'最新DLﾊﾟﾀｰﾝID取得	
	xSql ="SELECT IsNull(MAX(ﾊﾟﾀｰﾝID),0) AS 最新 FROM M_DLﾊﾟﾀｰﾝ" 

	objRS.Open xSql,objConn,3

	if err<>0 then
		Call csOutputLogTxt(Err.Number,"afInsDLPattern(download.asp):" & Err.Description & "【SQL】" & xSql, "Error", apstrPrcID)
		call asErrorHTML(99)
		exit function
	end if
	
	xMaxID=clng(objRS("最新"))+1
	objRS.Close
	
	aplngDLPatternID=xMaxID
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	'M_DLﾊﾟﾀｰﾝ登録
	xSql = "INSERT INTO M_DLﾊﾟﾀｰﾝ ("
	xSql = xSql & " DLﾃｰﾌﾞﾙID "
	xSql = xSql & ",企業CD "
	xSql = xSql & ",店舗CD "
	xSql = xSql & ",利用区分 "
	xSql = xSql & ",ﾊﾟﾀｰﾝID "
	xSql = xSql & ",ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & ",ﾌｧｲﾙ名称 "
	xSql = xSql & ",出力ﾌｫｰﾏｯﾄ "
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " VALUES ("
	xSql = xSql & apintDLTblID
	xSql = xSql & "," & aplngKigyoCd
	if cint(agintComType)<>4 then
		xSql = xSql & ",0"			
	else
		xSql = xSql & "," & aplngTenpoCd
	end if
	xSql = xSql & "," & apintRiyoKbn
	xSql = xSql & "," & xMaxID
	xSql = xSql & ",'" & Request("txtPatternNm") & "'"
	xSql = xSql & ",'" & Request("txtDLFileNm") & "'"
	xSql = xSql & "," & Request("rdoFormat")
	xSql = xSql & ",'" & apstrUserID & "'"
	xSql = xSql & ",'" & cfSetDatetime & "')"
	
	objConn.execute xSql,xCnt
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsDLPattern(download.asp):" & err.Description & "【SQL】" & xSql , "Error", apstrPrcID)
		objConn.RollbackTrans
		call asErrorHTML(99)
		exit function
	end if

	xSql = "INSERT INTO M_DLﾊﾟﾀｰﾝ詳細 ("
	xSql = xSql & " ﾊﾟﾀｰﾝID"
	xSql = xSql & ",表示順位"
	xSql = xSql & ",項目列番"
	xSql = xSql & ",集計区分"
	xSql = xSql & ",ﾕｰｻﾞID"
	xSql = xSql & ",更新日付)"
	xSql = xSql & " SELECT"
	xSql = xSql & " " & xMaxID
	xSql = xSql & ",表示順位"
	xSql = xSql & ",項目列番"
	xSql = xSql & ",集計区分"
	xSql = xSql & ",'" & apstrUserID & "'"
	xSql = xSql & ",'" & cfSetDatetime & "'"
	xSql = xSql & " FROM WM_DLﾊﾟﾀｰﾝ詳細"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
	xSql = xSql &   " AND 作成日時='" & apstrSysDateTime & "'"

	objConn.execute xSql,xCnt
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsDLPattern(download.asp):" & err.Description & "【SQL】" & xSql , "Error", apstrPrcID)
		objConn.RollbackTrans
		call asErrorHTML(99)
		exit function
	end if

	objConn.CommitTrans
		
	afInsDLPattern=true
	
end function
%>

<%
function afExeKick()
'************************************************************************
'*  関数名　　: afExeKick() 
'*  版数　　　: 001
'*  機能概要　: exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand

On error Resume Next

	afExeKick = False
	
	xCommand = right("00000000000000000000" & apstrSessionID,20)	'セッションID
	xCommand = xCommand & apstrSysDateTime					'更新日付

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gwp150.exe " & xCommand & ASPIT_TYPE
	Set wshShell=Nothing
	
	if err<>0 then
		call csOutputLogTxt(err.number, "afExeKick(download.asp):" & err.Description , "Error", apstrPrcID)
		call asErrorHTML(99)
		exit function
	end if
	
	afExeKick = True
	
End Function
%>

<%
Function afChkFile()
'************************************************************************
'*  関数名      : Function afChkFile()
'*  版数        : 001
'*  機能概要    : exe処理が終了したかどうか確認する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql

	afChkFile = False
	
	xSql = "SELECT 処理ﾌﾗｸﾞ FROM WM_DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql &   " AND 作成日時 = '" & apstrSysDateTime & "'"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) " & Err.Description & "：" & xSql, "Error", apstrPrcID)
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_DEL,SQL_DATA_NONE
		Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) ﾃﾞｰﾀが削除されています：" & xSql, "Error", apstrPrcID)
		Call asErrorHTML(2)
		Exit Function
	End Select
	Select Case CInt(xTemp(0,0))
	Case 0
		'処理ﾌﾗｸﾞ=0は処理中
		Call asLoopHTML
	Case Else
		'処理ﾌﾗｸﾞ=1は正常終了
		'処理ﾌﾗｸﾞ=0,1以外はエラー
		Call asErrorHTML(CInt(xTemp(0,0)))
	End Select
	
	afChkFile = True
	
End Function
%>


<%
Sub asLoopHTML()
'************************************************************************
'*  関数名      : Sub asLoopHTML()
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/11/30 Rev 7.11.30 新規作成 by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
	
%>
<body>
	<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=3&amp;txtDLFileNm=<%=request("txtDLFileNm")%>&amp;hidPatternID=<%=aplngDLPatternID%>&amp;hidSysDateTime=<%=apstrSysDateTime%>">
	<table WIDTH="100%" HEIGHT="100%">
	<tr VALIGN="middle">
		<td ALIGN="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" BORDERCOLOR="<% = GI_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = GI_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = GI_TABLE_FIELD %>" HEIGHT="40px" VALIGN="middle">
			<td nowrap WIDTH="300px" ALIGN="center">
				<font color="red">
					<b><marquee>＜只今、対象データの圧縮ファイルを作成中です。しばらくお待ち下さい。＞</marquee></b>
				</font>
			</td>
		</tr>
		</table>
		</td>
	</tr>
	</table>
</body>
<%
End Sub
%>


<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML(pErr)
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'*              : Rev 16.4.11  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
	
	xOnload=""
	'エラー分別
	Select Case CInt(pErr)
	Case 1
		xMsg = "圧縮ファイルの作成が正常に終了しました"
		xOnload="frmDL.submit();"
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("顧客実績ダウンロード")
	Case 3
		xMsg = "対象データがありませんでした"
	Case 2
		xMsg = "処理がタイムアウトになりました<br>対象データが多すぎる可能性があります。<br>条件を絞り込んで再度実行してください"
	Case 4
		xMsg = "同じ名称で登録済みです。<br>ダウンロードパターン名を変更してください。"
	Case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	Case Else
		xMsg = "データの作成に失敗しました<br>時間をおいて再度実行してください"
	End Select
	
%>
<body onload="<%=xOnload%>" onunload="ajDisable();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font>
			<br><br>
			<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
			<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false">
			
				<input type="hidden" name="txtDLFileNm" value="<%=agstrDLNm%>">
				<input type="hidden" name="hidSysDateTime" value="<%=apstrSysDateTime%>">
				<input type="hidden" name="hidPhase" value="4">
			</form>
		</td>
	</tr>
	</table>
	</center>
</body>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward();

function ajDisable(){
	parent.opener.parent.fraMeisai.frmMeisai.hidPatternID.value=<%=aplngDLPatternID%>;
	parent.opener.parent.fraMeisai.frmMeisai.btnDL.disabled=false;
	if (parent.opener.parent.fraMeisai.frmMeisai.hidPatternID.value!=0){
		if (parent.opener.parent.fraMeisai.frmMeisai.btnUser!=null){
		parent.opener.parent.fraMeisai.frmMeisai.btnUser.disabled=false;}
	}
}
//-->
</script>

</html>
	
<%
End Sub
%>

<%
Function afFileDL()
'************************************************************************
'*  関数名      : Function afFileDL()
'*  版数        : 001
'*  機能概要    : CABファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	xPath=CCur(apstrSessionID) & Replace(Replace(Replace(apstrSysDateTime,"/",""),":","")," ","")
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	FileNm = agstrDLNm & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	If not FSO.FileExists(ReadDirectory & FileNm) Then
		afFileDL = False
		Call asErrorHTML(3)
		Exit Function
	End If

	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	Response.BinaryWrite Buffer
	FSO.deleteFile ReadDirectory & FileNm
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	
	afFileDL = True

End Function
%>

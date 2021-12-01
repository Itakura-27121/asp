<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ﾀﾞｳﾝﾛｰド処理
'*  備考        :
'*  更新履歴    : 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*              : Rev 12.3.27 レスポンス改善 by 田坂
'*              : Rev 12.12.13 ﾊﾞｸﾞ修正(ﾊﾟﾀｰﾝ登録時のDBｴﾗｰ)
'*              :              SVRﾛｸﾞｲﾝ時の店舗検索にて検索実行ｴﾗｰのﾊﾞｸﾞ修正 by 高木
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<title>売上ダウンロードデータ作成中</title>
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

function afPatternIDSet(){
	if (window.opener.parent.fraMeisai.frmMeisai!=undefined){
		if (window.opener.parent.fraMeisai.frmMeisai.hidDLPatternID!=undefined){
			window.opener.parent.fraMeisai.frmMeisai.hidDLPatternID.value=<%=request("hidDLPatternID")%>
		}
	}
}

//ﾀﾞｳﾝﾛｰﾄﾞ終了後、ﾊﾟﾀｰﾝ登録済み処理
function ajDisable(){
	if (window.opener.parent.fraMeisai.frmMeisai!=undefined){
		if (window.opener.parent.fraMeisai.frmMeisai.btnDL!=undefined){
			window.opener.parent.fraMeisai.frmMeisai.btnDL.disabled=false;
		}
	}
}
function ajchk(pErr){
	if (pErr==4){
		if (window.opener.parent.fraMeisai.frmMeisai.txtDLPatternNm!=undefined){
			window.opener.parent.fraMeisai.frmMeisai.txtDLPatternNm.focus();
		}
	}
}
//ﾀﾞｳﾝﾛｰﾄﾞ終了処理
function ajDLend(){
	window.opener.ajDLend();
}
//-->
</script>
<%
	

Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業
Dim aglngTenpoCd				'ﾛｸﾞｲﾝ店舗
Dim agstrPrcID					'ﾌﾟﾛｸﾞﾗﾑID
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrSessionID				'ｾｯｼｮﾝID
Dim agintComType				'利用区分(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR(ﾛｸﾞｲﾝ情報))
Dim agintDLTblID				'DLﾃｰﾌﾞﾙID
Dim agintPhase					'ﾌｪｰｽﾞ(1:ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀより遷移 2:ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝより遷移 3:ﾀﾞｳﾝﾛｰﾄﾞ終了確認)
Dim agGetPatternTotal			'重複ﾁｪｯｸ用
Dim agGetPatternData()			'重複ﾁｪｯｸ用
Dim agintRiyoKbn				'利用区分(DLﾃｰﾌﾞﾙより)
Dim agstrUserID					'ﾕｰｻﾞID
Dim agstrDLNm					'ﾀﾞｳﾝﾛｰﾄﾞ名称
Dim agintTukihiKbn				'月日区分
Dim aglngDLKigyoCd				'ﾀﾞｳﾝﾛｰﾄﾞ企業
Dim aglngDLPatternID			'ﾊﾟﾀｰﾝID
Dim agstrSaisin					'ﾊﾟﾀｰﾝID(max)

Const CON_SUBKBN =1			'ｻﾌﾞ区分(売上=1)

	'メイン処理
	call Main		
	
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************


	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrPrcID	   = Session("PROCID")
	agstrUserID	   = Session("LogonID")							'ﾕｰｻﾞｰID
	agstrSessionID = session.SessionID							'ｾｯｼｮﾝID
	if request("hidWkTime")<>"" then
		agstrSysDate=request("hidWkTime")
	else		
		agstrSysDate=cfSetDatetime
	end if
	agintComType = Session("wk_ComType")
	agintDLTblID = request("hidDLTblID")
	agintRiyoKbn = request("hidRiyoKbn")
	agintTukihiKbn = request("hidTukihiKbn")
	aglngDLKigyoCd = request("hidDLKigyoCd")
	agintPhase = request("hidPhase")
	agstrDLNm = request("txtDLFileNm")
	aglngDLPatternID = request("hidDLPatternID")
	agstrSaisin = request("hidDLPatternID")


	select case agintPhase

		case 1,2	'1:ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀより遷移 2:ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝより遷移
			'更新
			if Not(cfUpdate()) then exit sub
			
			if not (afExeKick()) then exit sub
			
			call asLoopHTML
			
		case 3
			'ﾀﾞｳﾝﾛｰﾄﾞ終了確認
			if not (afChkFile()) then exit sub

		case 4
				'CABファイルのダウンロード
			if not(afFileDL()) then
				exit Sub
			end If
	end select	
	
end sub

function cfUpdate()
'************************************************************************
'*  関数名　　: cfUpdate() 
'*  機能概要　: 表示目の表示順取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常時、False:異常時
'*  備考　　　:
'*  更新履歴　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*  更新履歴　: Rev 12.3.27 レスポンス改善 by 田坂
'*  		  : Rev 12.12.13 ﾊﾞｸﾞ修正(ﾊﾟﾀｰﾝ登録時のDBｴﾗｰ)
'*			　:				 SVRﾛｸﾞｲﾝ時の店舗検索にて検索実行ｴﾗｰのﾊﾞｸﾞ修正 by 高木
'************************************************************************
Dim xIdx
Dim xCnt		            'レコード数(OUT)
Dim xStr
Dim agDispKomoku			'DL項目名
Dim agDispRetuban			'項目列番
Dim agDispJyun				'表示順位
Dim agDispSyukeiKbn			'集計区分
Dim apTableName				'テーブル名称

Dim apWhereBun				'where文
Dim apTaisyoKikan_S			'対象期間(開始)
Dim apTaisyoKikan_E			'対象期間(終了)
Dim apSelKigyo				'選択企業
Dim apSelGyotai				'選択業態
Dim apSelTiku				'選択地区
Dim apSelTenpo				'選択店舗

Dim xString

on error resume next

	cfUpdate = false

		'データベース接続
	if not cfConnectDatabase then
		exit function
	end if

	agDispKomoku = split(request("hidDispKomoku"),",")
	agDispRetuban = split(request("hidDispRetuban"),",")
	agDispJyun = split(request("hidDispJyun"),",")
	agDispSyukeiKbn = split(request("hidDispSyukeiKbn"),",")

	' 操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, agstrSysDate)
	End If

'DLﾊﾟﾀｰﾝ登録有時
	if cint(agintPhase)=1 and cint(request("hidPatternToroku"))=1 then

	'DLﾊﾟﾀｰﾝ名称重複ﾁｪｯｸ
		xStr = "select top 1 ﾊﾟﾀｰﾝ名称 from M_DLﾊﾟﾀｰﾝ,M_DL管理 "
		xStr = xStr & " where M_DLﾊﾟﾀｰﾝ.企業CD=" & aglngKigyoCd & " and ﾊﾟﾀｰﾝ名称='" & request("txtDLPatternNm") & "'"
		xStr = xStr & " and ｻﾌﾞ区分=" & CON_SUBKBN
		xStr = xStr & " and (M_DLﾊﾟﾀｰﾝ.利用区分=0 or M_DLﾊﾟﾀｰﾝ.利用区分=" & agintComType & ") "
		xStr = xStr & " and M_DL管理.DLﾃｰﾌﾞﾙID = M_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID "
		xStr = xStr & " and M_DL管理.利用区分 = M_DLﾊﾟﾀｰﾝ.利用区分 "

	
		select case cfMkArraySearchData(xStr,agGetPatternTotal,agGetPatternData,false)
			case SQL_NG
			'エラー
				call csOutputLogTxt(err.number, "afGetGatudo(search.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
				call asErrorHTML(99)
				call cfCloseDatabase
				exit function
			case SQL_DATA_NONE
			'検索データ無し
			case SQL_SUCCESS
			'重複有
				call asErrorHTML(4)
				exit function
		end select


'最新DLﾊﾟﾀｰﾝID取得	
		xStr ="select isnull(max(ﾊﾟﾀｰﾝID),0)as 最新 from M_DLﾊﾟﾀｰﾝ " 

		objRS.Open xStr,objConn,3

		if err<>0 then
			Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", Session("PROCID"))
			call asErrorHTML(99)
			call cfCloseDatabase
			exit function
		end if


		agstrSaisin=objRS("最新")
		objRS.Close
	
		agstrSaisin=cint(agstrSaisin) +1

		objConn.BeginTrans
	
'M_DLﾊﾟﾀｰﾝ登録
		xStr = "INSERT INTO M_DLﾊﾟﾀｰﾝ ("
		xStr = xStr & " DLﾃｰﾌﾞﾙID "
		xStr = xStr & ",企業CD "
		xStr = xStr & ",店舗CD "
		xStr = xStr & ",利用区分 "
		xStr = xStr & ",ﾊﾟﾀｰﾝID "
		xStr = xStr & ",ﾊﾟﾀｰﾝ名称 "
		xStr = xStr & ",ﾌｧｲﾙ名称 "
		xStr = xStr & ",出力ﾌｫｰﾏｯﾄ "
		xStr = xStr & ",ﾕｰｻﾞID"
		xStr = xStr & ",更新日付)"
		xStr = xStr & " VALUES ("
		xStr = xStr & agintDLTblID
		xStr = xStr & "," & aglngKigyoCd
		if cint(agintComType)<>4 then
			xStr = xStr & "," & 0			
		else
			xStr = xStr & "," & aglngTenpoCd
		end if
		xStr = xStr & "," & agintRiyoKbn
		xStr = xStr & "," & agstrSaisin
		xStr = xStr & ",'" & request("txtDLPatternNm") & "'"
		xStr = xStr & ",'" & request("txtDLFileNm") & "'"
		xStr = xStr & "," & request("rdoFormat")
		xStr = xStr & ",'" & agstrUserID & "'"
		xStr = xStr & ",'" & agstrSysDate & "')"
	
		objConn.execute xStr,xCnt
	
		if err<>0 then
			call csOutputLogTxt(err.number, "cfUpdate(download.asp):" & err.Description & "【SQL】" & xStr , "Error", Session("PROCID"))
			objConn.RollbackTrans
			call asErrorHTML(99)
			call cfCloseDatabase	'DB接続解除
			exit function
		end if

'M_DLﾊﾟﾀｰﾝ詳細登録

		for xIdx = 0 to Ubound(agDispKomoku)

			xStr = "INSERT INTO M_DLﾊﾟﾀｰﾝ詳細 ("
			xStr = xStr & " ﾊﾟﾀｰﾝID "
			xStr = xStr & ",表示順位 "
			xStr = xStr & ",項目列番 "
			xStr = xStr & ",集計区分 "
			xStr = xStr & ",ﾕｰｻﾞID"
			xStr = xStr & ",更新日付)"
			xStr = xStr & " VALUES ("
			xStr = xStr & agstrSaisin
			xStr = xStr & "," & Trim(agDispJyun(xIdx))
			xStr = xStr & "," & Trim(agDispRetuban(xIdx))
			xStr = xStr & "," & Trim(agDispSyukeiKbn(xIdx))
			xStr = xStr & ",'" & agstrUserID & "'"
			xStr = xStr & ",'" & agstrSysDate & "')"
	
			objConn.execute xStr,xCnt
	
			if err<>0 then
				call csOutputLogTxt(err.number, "cfUpdate(download.asp):" & err.Description & "【SQL】" & xStr , "Error", Session("PROCID"))
				objConn.RollbackTrans
				call asErrorHTML(99)
				call cfCloseDatabase	'DB接続解除
				exit function
			end if
	
		next


		objConn.CommitTrans

	end if

	'レスポンス改善 by yamamura--s 2012.3.26
	xStr ="select ﾃｰﾌﾞﾙ名 from M_ﾃｰﾌﾞﾙ管理 where DLﾃｰﾌﾞﾙID=" & agintDLTblID 

	objRS.Open xStr,objConn,3

	if err<>0 then
		Call csOutputLogTxt(Err.Number,"asInsert(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", Session("PROCID"))
		call asErrorHTML(99)
		call cfCloseDatabase
		exit function
	end if

	apTableName=objRS("ﾃｰﾌﾞﾙ名")

'where文作成開始----------------------------------
	if cint(agintTukihiKbn)=0 then
		apTaisyoKikan_S = request("hidSelYear_S") & "/" & right("0" & request("hidSelMonth_S"),2) & "/" & right("0" & request("hidSelDay_S"),2)
		apTaisyoKikan_E = request("hidSelYear_E") & "/" & right("0" & request("hidSelMonth_E"),2) & "/" & right("0" & request("hidSelDay_E"),2)
		apWhereBun = "where 売上日 >= '" & apTaisyoKikan_S & "' and 売上日 <= '" & apTaisyoKikan_E & "' "
	else
		apTaisyoKikan_S=request("hidSelYear_S") & "/" & right("0" & request("hidSelMonth_S"),2)
		apTaisyoKikan_E=request("hidSelYear_E") & "/" & right("0" & request("hidSelMonth_E"),2)
		apWhereBun = "where 売上年月 >= '" & apTaisyoKikan_S & "' and 売上年月 <= '" & apTaisyoKikan_E & "' "
	end if
	
	apSelKigyo = request("hidSelKigyo")
	apSelGyotai = request("hidSelGyotai")
	apSelTiku = request("hidSelTiku")
	'-- 店舗CD格納	
	if CInt(Right(agstrPrcID,1))= "3" then
		'-- SVRﾛｸﾞｲﾝ時、「企業CD(0埋め)+店舗CD(0埋め)」を'で括る
		apSelTenpo = ""
		xString = split(request("hidSelTenpo"),",")
		for xIdx = 0 to Ubound(xString)
			if xIdx > 0 then apSelTenpo = apSelTenpo & ","
			apSelTenpo = apSelTenpo & "'" & xString(xIdx) & "'"
		next
	else
		apSelTenpo = request("hidSelTenpo")
	end if	

	apWhereBun = apWhereBun & " and exists (select 'X' from M_店舗 "
	apWhereBun = apWhereBun &             " where 企業CD = " & apTableName & ".企業CD "
	apWhereBun = apWhereBun &             " and 店舗CD = " & apTableName & ".店舗CD "

	if cint(agintComType)<>4 then
	'店舗以外
		if apSelKigyo <> "" then
		'FCｼﾞｰ、FCｻﾞｰ
			if apSelKigyo<>"NOSELECT" then
				apWhereBun = apWhereBun & " and M_店舗.企業CD in (" & apSelKigyo & ") "	
			end if
		else
		'通常
			if agstrPrcID<>"GAF673" then 
				apWhereBun = apWhereBun & " and M_店舗.企業CD = " & aglngKigyoCd
			end if
		end if

		if apSelTenpo <> "" and apSelTenpo <> "NOSELECT" then
			if InStr(apSelTenpo, "NOSELECT") = 0 then
				if CInt(Right(agstrPrcID,1))= "3" then
					'-- SVRﾛｸﾞｲﾝ時
					apWhereBun = apWhereBun & " AND RIGHT('0000000'+CONVERT(Varchar,企業CD),8)"
					apWhereBun = apWhereBun &     "+RIGHT('000'+CONVERT(Varchar,店舗CD),4) IN (" & apSelTenpo & ") "
				else
					apWhereBun = apWhereBun & " and M_店舗.店舗CD in (" & apSelTenpo & ") "
				end if
			end if
		end if
		
		'業態
		if apSelGyotai <> "" and apSelGyotai <> "NOSELECT" then
			if InStr(apSelGyotai, "NOSELECT") = 0 then
				apWhereBun = apWhereBun & " and M_店舗.業態CD in (" & apSelGyotai & ") "
			end if
		end if
		
		'地区
		if apSelTiku <> "" and apSelTiku <> "NOSELECT" then
			if InStr(apSelTiku, "NOSELECT") = 0 then
				apWhereBun = apWhereBun & " and M_店舗.地区CD in (" & apSelTiku & ") "
			end if
		end if
		
	else
	'店舗時
		apWhereBun = apWhereBun & " and M_店舗.企業CD = " & aglngKigyoCd
		apWhereBun = apWhereBun & " and M_店舗.店舗CD = " & aglngTenpoCd
	end if
	
	select case agstrPrcID
		case "GAF670"			
			apWhereBun = apWhereBun & " ) "
		case "GAF671"
			apWhereBun = apWhereBun & " and (企業CD=" & aglngKigyoCd
			apWhereBun = apWhereBun & " or FCｵｰﾅｰ企業CD=" & aglngKigyoCd & ")) "

		case "GAF672"
			apWhereBun = apWhereBun & " and (企業CD=" & aglngKigyoCd
			apWhereBun = apWhereBun & " or FCｻﾞｰ企業CD=" & aglngKigyoCd & ")) "
		case "GAF673"
			apWhereBun = apWhereBun & "		and exists (select 'X' from M_SVR担当店舗 "
			apWhereBun = apWhereBun &          "		where 企業CD=M_店舗.企業CD "
			apWhereBun = apWhereBun &          "		and 店舗CD=M_店舗.店舗CD "
			apWhereBun = apWhereBun &          "		and ﾛｸﾞｲﾝ企業CD=" & aglngKigyoCd
			apWhereBun = apWhereBun &          "		and ﾛｸﾞｲﾝﾕｰｻﾞID='" & agstrUserID & "')) "
	end select

	'レスポンス改善 by yamamura--e 2012.3.26

'where文の作成終了----------------------------------



'WM_DLﾊﾟﾀｰﾝ作成
	
	
	' "'"をエスケープのため"$"に置換(実行exeで戻す)
	apWhereBun = replace(apWhereBun,"'","$")
	
	xStr = "INSERT INTO WM_DLﾊﾟﾀｰﾝ ("
	xStr = xStr & " SESSIONID "
	xStr = xStr & ",作成日時 "
	xStr = xStr & ",DLﾃｰﾌﾞﾙID "
	xStr = xStr & ",企業CD "
	xStr = xStr & ",店舗CD "
	xStr = xStr & ",DL管理企業CD "
	xStr = xStr & ",利用区分 "
	if cint(agintPhase)=1 then
		xStr = xStr & ",ﾊﾟﾀｰﾝ名称 "
	end if
	xStr = xStr & ",ﾌｧｲﾙ名称 "
	xStr = xStr & ",出力ﾌｫｰﾏｯﾄ "
	xStr = xStr & ",WHERE文)"
	xStr = xStr & " select top 1 "
	xStr = xStr & agstrSessionID
	xStr = xStr & ",'" & agstrSysDate & "'"
	xStr = xStr & "," & agintDLTblID
	xStr = xStr & "," & aglngKigyoCd
	if cint(agintComType)<>4 then
		xStr = xStr & ",0"
	else
		xStr = xStr & "," & aglngTenpoCd
	end if
	if cint(agintPhase)=1 then
		xStr = xStr & "," & aglngDLKigyoCd
	else
		xStr = xStr & ",(select max(企業CD) from M_DL管理 where 企業CD in (" & aglngKigyoCd & ",0) "
		xStr = xStr & " and ｻﾌﾞ区分=" & CON_SUBKBN 
		xStr = xStr & " and 利用区分=" & agintRiyoKbn & ") "	
	end if
	xStr = xStr & "," & agintRiyoKbn
	if cint(agintPhase)=1 then
		xStr = xStr & ",'" & request("txtDLPatternNm") & "'"
	end if
	xStr = xStr & ",'" & request("txtDLFileNm") & "'"
	xStr = xStr & "," & request("rdoFormat")
	'where文
	xStr = xStr & ",'" & apWhereBun & "'"
	xStr = xStr & " from M_DL管理 "
	xStr = xStr & " where M_DL管理.DLﾃｰﾌﾞﾙID=" & agintDLTblID
	
	objConn.execute xStr,xCnt
	
	if err<>0 then
		call csOutputLogTxt(err.number, "cfUpdate(download.asp):" & err.Description & "【SQL】" & xStr , "Error", Session("PROCID"))
		call asErrorHTML(99)
		call cfCloseDatabase	'DB接続解除
		exit function
	end if
	
	
	
'WM_DLﾊﾟﾀｰﾝ詳細
	
	if cint(agintPhase)=1 and cint(request("hidPatternToroku"))=0 then	
	'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀより遷移 かつ ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝﾁｪｯｸなし

		for xIdx = 0 to Ubound(agDispKomoku)

			xStr = "INSERT INTO WM_DLﾊﾟﾀｰﾝ詳細 ("
			xStr = xStr & " SESSIONID "
			xStr = xStr & ",作成日時 "
			xStr = xStr & ",表示順位 "
			xStr = xStr & ",項目列番 "
			xStr = xStr & ",集計区分)"
			xStr = xStr & " VALUES ("
			xStr = xStr & agstrSessionID
			xStr = xStr & ",'" & agstrSysDate & "'"
			xStr = xStr & "," & Trim(agDispJyun(xIdx))
			xStr = xStr & "," & Trim(agDispRetuban(xIdx))
			xStr = xStr & "," & Trim(agDispSyukeiKbn(xIdx)) & ")"
	
			objConn.execute xStr,xCnt
	
			if err<>0 then
				call csOutputLogTxt(err.number, "cfUpdate(download.asp):" & err.Description & "【SQL】" & xStr , "Error",Session("PROCID"))
				objConn.RollbackTrans
				call asErrorHTML(99)
				call cfCloseDatabase	'DB接続解除
				exit function
			end if
	
		next
	
	else
		xStr = "insert into WM_DLﾊﾟﾀｰﾝ詳細 ("
		xStr = xStr & " SESSIONID "
		xStr = xStr & ",作成日時 "
		xStr = xStr & ",表示順位 "
		xStr = xStr & ",項目列番 "
		xStr = xStr & ",集計区分)"
		xStr = xStr & " select "
		xStr = xStr & agstrSessionID
		xStr = xStr & ",'" & agstrSysDate & "'"
		xStr = xStr & ",表示順位 "
		xStr = xStr & ",項目列番 "
		xStr = xStr & ",集計区分 "
		xStr = xStr & " from M_DLﾊﾟﾀｰﾝ詳細 "
		if cint(agintPhase)=1 then
			xStr = xStr & " where ﾊﾟﾀｰﾝID = " & agstrSaisin
		else
			xStr = xStr & " where ﾊﾟﾀｰﾝID = " & aglngDLPatternID
		end if
	
		objConn.execute xStr,xCnt
	
		if err<>0 then
			call csOutputLogTxt(err.number, "cfUpdate(download.asp):" & err.Description & "【SQL】" & xStr , "Error", Session("PROCID"))
			call asErrorHTML(99)
			call cfCloseDatabase	'DB接続解除
			exit function
		end if

	end if

	call cfCloseDatabase	'DB接続解除
		
	cfUpdate = true
	
End function
%>
<%
Function afExeKick()
'************************************************************************
'*  関数名      : Function afExeKick()
'*  版数        : 001
'*  機能概要    : exe起動
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand

	afExeKick = False
	
	xCommand = right("00000000000000000000" & agstrSessionID,20)	'セッションID
	xCommand = xCommand & agstrSysDate					'更新日付

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gwp150.exe " & xCommand & ASPIT_TYPE
	Set wshShell=Nothing
	
	afExeKick = True
End Function
%>
<%
Sub asLoopHTML()
'************************************************************************
'*  関数名      : Sub asLoopHTML()
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/11/30 Rev 7.11.30 新規作成 by 田村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
	
%>
<body>
	<META HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=3&hidWkTime=<%=agstrSysDate%>&txtDLFileNm=<%=agstrDLNm%>&hidDLPatternID=<%=agstrSaisin%>">
	<table WIDTH="100%" HEIGHT="100%">
	<tr VALIGN="middle">
		<td ALIGN="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0"
		 BORDERCOLOR="<% = PURCHASE_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = PURCHASE_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = PURCHASE_TABLE_FIELD %>" HEIGHT="40px" VALIGN="middle">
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
Function afChkFile()
'************************************************************************
'*  関数名      : Function afChkFile()
'*  版数        : 001
'*  機能概要    : exe処理が終了したかどうか確認する
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql

	afChkFile = False
	
	xSql = "SELECT 処理ﾌﾗｸﾞ FROM WM_DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND 作成日時 = '" & Request("hidWkTime") & "'"
	'検索データの取得
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	Case SQL_NG
		Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) " & Err.Description & "：" & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(99)
		Exit Function
	Case SQL_DATA_DEL,SQL_DATA_NONE
		Call csOutputLogTxt(Err.Number, "afChkFile(download.asp) " & Err.Description & "：" & xSql, "Error",Session("PROCID"))
		Call asErrorHTML(3)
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
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML(pErr)
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
	
	xOnload=""
	'エラー分別
	Select Case CInt(pErr)
	Case 1
		xMsg = "圧縮ファイルの作成が正常に終了しました"
		xOnload="afPatternIDSet();frmDL.submit();"
	Case 3
		xMsg = "対象データがありませんでした"
	Case 2
		xMsg = "処理がタイムアウトになりました<br>対象データが多すぎる可能性があります。<br>条件を絞り込んで再度実行してください"
	Case 4
		xMsg = "登録済みです。<br>ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ名を変更してください。"
	Case 99
		xMsg = "データベースエラー(管理者に問い合わせてください"
	Case Else
		xMsg = "データの作成に失敗しました<br>時間をおいて再度実行してください"
	End Select
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, request("hidWkTime"))
	End If
	
%>
<body onload="ajchk(<%=pErr%>);ajDLend();<%=xOnload%>" onunload="ajDisable();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<font color="red"><strong><% = xMsg %><strong></font>
			<br><br>
			<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
			<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false" >
			
				<input type="hidden" name="hidDLPatternID" value="<%=agstrSaisin%>">
				<input type="hidden" name="txtDLFileNm" value="<%=agstrDLNm%>">
				<input type="hidden" name="hidWkTime" value="<%=agstrSysDate%>">
				<input type="hidden" name="hidPhase" value="4">
			</form>
		</td>
	</tr>
	</table>
	</center>
<script Language="JavaScript">
<!--

	
-->
</script>
</body>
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
'*  更新履歴　　: 2007/11/30 Rev 7.11.30 新規作成 by 田村
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	xPath=CCur(agstrSessionID) & Replace(Replace(Replace(agstrSysDate,"/",""),":","")," ","")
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
	Response.Buffer = False
	
	afFileDL = True

End Function
%>

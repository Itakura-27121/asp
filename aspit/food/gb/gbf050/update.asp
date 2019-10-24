<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: データ更新
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%

'□□□□□□□□□□□　引継情報　□□□□□□□□□□□
	Dim aglngInTenpoCd		'入力店舗CD
	Dim aglngSyainCd		'社員CD
	Dim agintSyainKbn		'社員区分
	Dim aglngTenpoCd		'店舗CD
	Dim aglngBusyoCd		'部署CD
	Dim agstrDate			'日付
	Dim agintKinmKbn		'勤務区分
	Dim aghidKinmKbn		'勤務区分(元データ)
	Dim agstrSyukkin		'出勤時間
	Dim aghidSyukkin		'出勤時間(元データ)
	Dim agstrTaisya			'退社時間
	Dim aghidTaisya			'退社時間(元データ)
	Dim agstrRest1S			'休憩1開始時間
	Dim aghidRest1S			'休憩1開始時間(元データ)
	Dim agstrRest1E			'休憩1終了時間
	Dim aghidRest1E			'休憩1終了時間(元データ)
	Dim agstrRest2S			'休憩2開始時間
	Dim aghidRest2S			'休憩2開始時間(元データ)
	Dim agstrRest2E			'休憩2終了時間
	Dim aghidRest2E			'休憩2終了時間(元データ)
	Dim agstrRest3S			'休憩3開始時間
	Dim aghidRest3S			'休憩3開始時間(元データ)
	Dim agstrRest3E			'休憩3終了時間
	Dim aghidRest3E			'休憩3終了時間(元データ)
	Dim agcurTan1			'単価1時間
	Dim agcurTan2			'単価2時間
	Dim agcurTan3			'単価3時間
	Dim agcurTan4			'単価3時間
	Dim agcurWork			'実労働時間
	Dim agcurRest1			'休憩1時間
	Dim agcurRest2			'休憩2時間
	Dim agcurRest3			'休憩3時間

	Dim agstrShimeM			'締年月度
	Dim agstrShimeMPA		'締年月度PA
	Dim agstrGetudoSDay		'月度開始日
	Dim agstrGetudoEDay		'月度最終日
	Dim agstrGetudoEDayPA	'月度最終日PA
	
'□□□□□□□□□□□　変数宣言　□□□□□□□□□□□
	Dim agintCnt		'データ件数
	Dim aglngKigyoCd	'企業CD
	Dim agstrUserId		'ﾛｸﾞｲﾝID
	
	call Main
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")	'企業CD
	agstrUserId = Session("LogonID")	'ﾛｸﾞｲﾝID
	
	aglngSyainCd = split(Request("hidSyainCd"),",")				'社員CD
	agintSyainKbn = split(Request("hidSyainKbn"),",")			'社員区分
	aglngTenpoCd = split(Request("hidTenpoCd"),",")				'店舗CD
	aglngBusyoCd = split(Request("hidBusyoCd"),",")				'部署CD
	agstrDate = split(Request("hidWorkDate"),",")				'日付
	agintKinmKbn = split(Request("txtKinmKbn"),",")				'勤務区分
	aghidKinmKbn = split(Request("hidKinmKbn"),",")				'勤務区分(元データ)
	agstrSyukkin = split(cfSetSpace(Request("txtSyukkin")),",")	'出勤時間
	aghidSyukkin = split(cfSetSpace(Request("hidSyukkin")),",")	'出勤時間(元データ)
	agstrTaisya = split(cfSetSpace(Request("txtTaikin")),",")	'退社時間
	aghidTaisya = split(cfSetSpace(Request("hidTaikin")),",")	'退社時間(元データ)
	agstrRest1S = split(cfSetSpace(Request("txtRest1S")),",")	'休憩1開始時間
	aghidRest1S = split(cfSetSpace(Request("hidRest1S")),",")	'休憩1開始時間(元データ)
	agstrRest1E = split(cfSetSpace(Request("txtRest1E")),",")	'休憩1終了時間
	aghidRest1E = split(cfSetSpace(Request("hidRest1E")),",")	'休憩1終了時間(元データ)
	agstrRest2S = split(cfSetSpace(Request("txtRest2S")),",")	'休憩2開始時間
	aghidRest2S = split(cfSetSpace(Request("hidRest2S")),",")	'休憩2開始時間(元データ)
	agstrRest2E = split(cfSetSpace(Request("txtRest2E")),",")	'休憩2終了時間
	aghidRest2E = split(cfSetSpace(Request("hidRest2E")),",")	'休憩2終了時間(元データ)
	agstrRest3S = split(cfSetSpace(Request("txtRest3S")),",")	'休憩3開始時間
	aghidRest3S = split(cfSetSpace(Request("hidRest3S")),",")	'休憩3開始時間(元データ)
	agstrRest3E = split(cfSetSpace(Request("txtRest3E")),",")	'休憩3終了時間
	aghidRest3E = split(cfSetSpace(Request("hidRest3E")),",")	'休憩3終了時間(元データ)
	agcurTan1 = split(Request("hidTan1"),",")					'単価1時間
	agcurTan2 = split(Request("hidTan2"),",")					'単価2時間
	agcurTan3 = split(Request("hidTan3"),",")					'単価3時間
	agcurTan4 = split(Request("hidTan4"),",")					'単価4時間
	agcurWork = split(Request("hidWork"),",")					'実労働時間
	agcurRest1 = split(Request("hidRest1"),",")					'休憩1時間
	agcurRest2 = split(Request("hidRest2"),",")					'休憩2時間
	agcurRest3 = split(Request("hidRest3"),",")					'休憩3時間

	agintCnt = ubound(aglngSyainCd)					'データ件数
	
	call afUpdateChk	'更新ﾁｪｯｸ
	
end sub
%>

<%
sub afUpdateChk
'************************************************************************
'*  関数名　　: afUpdateChk()
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀ取得(社員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apstrSQL	'SQL
Dim apintTemp
Dim apstrTemp()

	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(99)	'接続エラー
		exit sub
	end if

	apstrSQL = "SELECT 締年月度,締日,月度ﾌﾗｸﾞ,締年月度PA,締日PA,月度ﾌﾗｸﾞPA " & _
			   "FROM M_勤怠基本 LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD " & _
	           "WHERE M_勤怠基本.企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit sub	
	case SQL_SUCCESS
		if isnull(apstrTemp(3,0)) or apstrTemp(3,0)="" then
			agstrShimeMPA = "1900/01"
		else
			agstrShimeMPA = apstrTemp(3,0)
		end if	
		if isnull(apstrTemp(0,0)) or apstrTemp(0,0)="" then
			agstrShimeM = "1900/01"
		else
			agstrShimeM = apstrTemp(0,0)
		end if	
	end select

	call csGetGetudoDate(agstrShimeM,apstrTemp(1,0),apstrTemp(2,0),agstrGetudoSDay,agstrGetudoEDay)
	call csGetGetudoDate(agstrShimeMPA,apstrTemp(4,0),apstrTemp(5,0),agstrGetudoSDay,agstrGetudoEDayPA)

	objConn.BeginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ
	
	for apintIdx=0 to agintCnt
		'ﾃﾞｰﾀ更新ﾁｪｯｸ
		if Trim(agintKinmKbn(apintIdx)) <> Trim(aghidKinmKbn(apintIdx)) or _
		   Trim(agstrSyukkin(apintIdx)) <> Trim(aghidSyukkin(apintIdx)) or _
		   Trim(agstrTaisya(apintIdx)) <> Trim(aghidTaisya(apintIdx)) or _
		   Trim(agstrRest1S(apintIdx)) <> Trim(aghidRest1S(apintIdx)) or _
		   Trim(agstrRest1E(apintIdx)) <> Trim(aghidRest1E(apintIdx)) or _
		   Trim(agstrRest2S(apintIdx)) <> Trim(aghidRest2S(apintIdx)) or _
		   Trim(agstrRest2E(apintIdx)) <> Trim(aghidRest2E(apintIdx)) or _
		   Trim(agstrRest3S(apintIdx)) <> Trim(aghidRest3S(apintIdx)) or _
		   Trim(agstrRest3E(apintIdx)) <> Trim(aghidRest3E(apintIdx)) then
			
			if (Trim(agstrDate(apintIdx)) <= agstrGetudoEDay and cint(agintSyainKbn(apintIdx)) = 0) then
				if agstrGetudoEDay = agstrGetudoEDayPA then
					call asDisplayMsg(5)
				else
					call asDisplayMsg(3)
				end if
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				exit sub
			end if
			 _
			if (Trim(agstrDate(apintIdx)) <= agstrGetudoEDayPA and cint(agintSyainKbn(apintIdx)) <> 0) then
				if agstrGetudoEDay = agstrGetudoEDayPA then
					call asDisplayMsg(5)
				else
					call asDisplayMsg(4)
				end if
				objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
				exit sub
			end if
			
			if not(afUpdate(apintIdx)) then exit sub	'ﾃﾞｰﾀ更新
			
		end if
	next
	
	objConn.CommitTrans		'ｺﾐｯﾄ
	
	call asDisplayMsg(1)	'正常終了
	
	'データベース接続解除
	call cfCloseDatabase
	
end sub
%>

<%
function afUpdate(apIdx)
'************************************************************************
'*  関数名　　: afUpdate()
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ更新
'*  引数　　　: apIdx:添え字
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx		'ﾙｰﾌﾟｶｳﾝﾀ
Dim apTemp			'Temp
Dim apintRecCont	'更新件数
	
	on error resume next
	
	afUpdate = false	'戻値初期化
	
	if Request("selTenpo")="NOSELECT" then
		aglngInTenpoCd = Trim(aglngTenpoCd(apIdx))
	else
		aglngInTenpoCd = Request("selTenpo")
	end if
	
'	if cint(Trim(agintKinmKbn(apIdx)))=2 then
'		xStr = "DELETE FROM B_勤怠F WHERE 企業CD = " & aglngKigyoCd & _
'			   " AND 社員CD = " & Trim(aglngSyainCd(apIdx)) & " AND 年月日 = '" & Trim(agstrDate(apIdx)) & "'"
'	else
		'SQL作成
		xStr = "SELECT 社員CD FROM B_勤怠F WHERE 企業CD = " & aglngKigyoCd & _
			   " AND 社員CD = " & Trim(aglngSyainCd(apIdx)) & " AND 年月日 = '" & Trim(agstrDate(apIdx)) & "'"
		'データ存在チェック
		select case (cfGetSearchData(xStr,apTemp,false))
		case SQL_SUCCESS
			'更新
			xStr = "UPDATE B_勤怠F SET " & _
				   "勤務区分 = " & Trim(agintKinmKbn(apIdx)) & "," & _
				   "出勤時間 = '" & Trim(agstrSyukkin(apIdx)) & "'," & _
				   "退勤時間 = '" & Trim(agstrTaisya(apIdx)) & "'," & _
				   "休憩1開始時間 = '" & Trim(agstrRest1S(apIdx)) & "'," & _
				   "休憩1終了時間 = '" & Trim(agstrRest1E(apIdx)) & "'," & _
				   "休憩2開始時間 = '" & Trim(agstrRest2S(apIdx)) & "'," & _
				   "休憩2終了時間 = '" & Trim(agstrRest2E(apIdx)) & "'," & _
				   "休憩3開始時間 = '" & Trim(agstrRest3S(apIdx)) & "'," & _
				   "休憩3終了時間 = '" & Trim(agstrRest3E(apIdx)) & "'," & _
				   "実労働時間 = " & Trim(agcurWork(apIdx)) & "," & _
				   "単価1時間 = " & Trim(agcurTan1(apIdx)) & "," & _
				   "単価2時間 = " & Trim(agcurTan2(apIdx)) & "," & _
				   "単価3時間 = " & Trim(agcurTan3(apIdx)) & "," & _
				   "単価4時間 = " & Trim(agcurTan4(apIdx)) & "," & _
				   "休憩1時間 = " & Trim(agcurRest1(apIdx)) & "," & _
				   "休憩2時間 = " & Trim(agcurRest2(apIdx)) & "," & _
				   "休憩3時間 = " & Trim(agcurRest3(apIdx)) & "," & _
				   "ﾕｰｻﾞID = '" & agstrUserId & "'," & _
				   "更新日付 = '" & cfSetDatetime & "' " & _
				   "WHERE 企業CD = " & aglngKigyoCd & " " & _
			       "AND 社員CD = " & Trim(aglngSyainCd(apIdx)) & " " & _
			       "AND 年月日 = '" & Trim(agstrDate(apIdx)) & "'"
				    
		case SQL_DATA_NONE
			'登録
			xStr = "INSERT INTO B_勤怠F (" & _
				   "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間," & _
				   "休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
				   "実労働時間,単価1時間,単価2時間,単価3時間,単価4時間,休憩1時間,休憩2時間,休憩3時間,入力店舗CD," & _
				   "ﾕｰｻﾞID,更新日付) VALUES (" & _
				   aglngKigyoCd & "," & Trim(aglngSyainCd(apIdx)) & ",'" & Trim(agstrDate(apIdx)) & "'," & _
				   Trim(aglngTenpoCd(apIdx)) & "," & Trim(aglngBusyoCd(apIdx)) & "," & _
				   Trim(agintKinmKbn(apIdx)) & ",'" & Trim(agstrSyukkin(apIdx)) & "','" & Trim(agstrTaisya(apIdx)) & "','" & _
				   Trim(agstrRest1S(apIdx)) & "','" & Trim(agstrRest1E(apIdx)) & "','" & _
				   Trim(agstrRest2S(apIdx)) & "','" & Trim(agstrRest2E(apIdx)) & "','" & _
				   Trim(agstrRest3S(apIdx)) & "','" & Trim(agstrRest3E(apIdx)) & "'," & _
				   Trim(agcurWork(apIdx)) & "," & Trim(agcurTan1(apIdx)) & "," & Trim(agcurTan2(apIdx)) & "," & _
				   Trim(agcurTan3(apIdx)) & "," & Trim(agcurTan4(apIdx)) & "," & Trim(agcurRest1(apIdx)) & "," & _
				   Trim(agcurRest2(apIdx)) & "," & Trim(agcurRest3(apIdx)) & "," & aglngInTenpoCd & ",'" & _
				   agstrUserId & "','" & cfSetDatetime & "')"
		case else
			call asDisplayMsg(99)
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			exit function
		end select
'	end if
	
	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	if err<>0 then
		'ﾛｸﾞ出力
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,false)
		call asDisplayMsg(99)
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		exit function
	else
		'ﾛｸﾞ出力
		call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,false)
	end if
	
	afUpdate = true	'戻値設定
	
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "正常に更新されました"
	case 2
		apstrMsg = "勤怠基本マスタが削除されています"
	case 3
		apstrMsg = "社員は勤怠締日『" & agstrGetudoEDay & "』以前のデータは入力できません"
	case 4
		apstrMsg = "パート･アルバイトは勤怠締日『" & agstrGetudoEDayPA & "』以前のデータは入力できません"
	case 5
		apstrMsg = "勤怠締日『" & agstrGetudoEDay & "』以前のデータは入力できません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body onload="frmCommand.submit();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>

</html>
<%
end sub
%>
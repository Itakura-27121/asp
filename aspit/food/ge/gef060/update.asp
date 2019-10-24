<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001 
'*  機能概要　　　: データのアップデート
'*  備考　　　　　: ※未使用ファイルです！※ 2011/10/04現在
'*  　　　　　　　:   更新処理は../gef140/update.aspを使用
'*  　　　　　　　:   ⇒Rev 11.10.4からはgef060/update_new.aspを使用 by 神田
'*  更新履歴　　　: 2001/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%

	Dim aglngKigyoCd		'企業CD
	Dim agstrShiftTime		'シフト開始時間
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim agintMaxRow			'更新件数
	Dim agstrHaichi()		'更新用配列
	Dim agstrTimeTbl(95,1)	'ﾀｲﾑﾃｰﾌﾞﾙ

	'INDEX
	Const COL_SYAIN = 0		'従業員CD	
	Const COL_DATE = 1		'年月日
	Const COL_TENPO = 2     '店舗CD
	Const COL_BUSYO = 3     '部署CD
	Const COL_KBN = 4       '勤務区分
	Const COL_STIME = 5     '出勤時間
	Const COL_ETIME = 6     '退勤時間
	Const COL_ROUDO = 7     '労働時間
	Const COL_KEIHI = 8     '人件費
	
	
	call asMain()
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
		
	'引継企業CD
	aglngKigyoCd = Session("wk_ComCD")
	
	'ﾌｪｰｽﾞ
	agintPhase = Request("hidPhase")
	'更新件数
	agintMaxRow = Request("hidMaxRow")
	'シフト開始時間
	agstrShiftTime = Request("hidShiftTime")

	'更新データの作成
	if Not(afGetData()) then exit sub
	if Not(afUpdData()) then exit sub
	'HTML作成
	call asDispHTML(1)

	
end sub

function afGetData()
'************************************************************************
'*  関数名　　: asGetData_Date()
'*  版数　　　: 001
'*  機能概要　: 更新データの作成
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim aplngSyainCd	'従業員CD
Dim apstrDay		'日付
Dim apintKinmKbn	'勤務区分
Dim aplngTenpoCd	'店舗CD
Dim aplngBusyoCd	'部署CD
Dim aparyTimeTbl	'ﾀｲﾑﾃｰﾌﾞﾙ
Dim xLoopRow		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xIdx2			'ﾙｰﾌﾟｶｳﾝﾀ
Dim xRow			'行番号
Dim xCol			'列番号
Dim aparyTanka()	'単価テーブル
Dim aparyTTime()	'単価時間
Dim apTemp()		'Temp
Dim xJinkenhi		'人件費
Dim xTemp			'Temp
Dim xFlg            'フラグ
Dim xStime
Dim xEtime
Dim apOuenFlg

	afGetData = false	'戻値初期化
	
	redim aparyTTime(TANKA_MAX - 1)
	
	'データ件数分繰り返す
	for xLoopRow = 0 to agintMaxRow
		erase agstrTimeTbl
		aplngSyainCd = Request("hidSyaiCd" & xLoopRow)			'従業員CD
		apstrDay = Request("hidDay" & xLoopRow)					'日付
		apintKinmKbn = Trim(Request("hidKinKbn" & xLoopRow))	'勤務区分
		aplngTenpoCd = Request("hidTenpo" & xLoopRow)			'店舗CD
		aplngBusyoCd = Request("hidBusyo" & xLoopRow)			'部署CD
		apOuenFlg = Request("hidOuen" & xLoopRow)				'応援フラグ
		aparyTimeTbl = Split(Request("hidcel" & xLoopRow),",")	'ﾀｲﾑﾃｰﾌﾞﾙ
	
		'勤務区分チェック
		if apintKinmKbn = "0" or apintKinmKbn = "1" then	
		'出勤
			'単価セット
			xStr = "SELECT " & _
				   "CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価1 ELSE 単価1 END " 
			for xIdx = 2 to TANKA_MAX 
				xStr = xStr & ",CASE WHEN 新単価開始日 <= '" & apstrDay & "' THEN 新単価" & xIdx & " ELSE 単価" & xIdx & " END " 
			next
			xStr = xStr & "FROM VM_従業員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aplngSyainCd
			'単価の取得
			select case cfMkArraySearchData(xStr,xTemp,aparyTanka,True)	
			case SQL_NG
			'エラー時
				call asDispHTML(99)
				exit function	
			end select
			'単価時間セット(ﾀｲﾑﾃｰﾌﾞﾙ)
			xStr = "PB_時間帯 " & aglngKigyoCd & ",'" & apstrDay & "'," & aplngTenpoCd & ",',M_企業勤務ﾊﾟﾀｰﾝ.開始時間'"
			select case cfMkArraySearchData(xStr,xTemp,apTemp,True)	
			case SQL_DATA_NONE
				redim apTemp(1,0)
				apTemp(0,0) = "00:00"
				apTemp(1,0) = "1"
			'	call asDispHTML(2)
			'	exit function	
			case SQL_NG
			'エラー時
				call asDispHTML(99)
				exit function
			end select
		    '単価時間設定(ﾀｲﾑﾃｰﾌﾞﾙ)
		    for xIdx = 0 To cfArrayCount(apTemp,2) - 1
		        If xIdx = cfArrayCount(apTemp,2) - 1 Then
		            xIdx2 = 0
		        Else
		            xIdx2 = xIdx + 1
		        End If
		        xStime = cint(cfGetCol(apTemp(0,xIdx),afTime(agstrShiftTime),0))
		        xEtime = cint(cfGetCol(apTemp(0,xIdx2),afTime(agstrShiftTime),0))
		        call cfSetTimeTbl2(xStime,xEtime,agstrTimeTbl,cint(apTemp(1,xIdx)),0,0)
		    Next

			for xIdx = 0 to TANKA_MAX - 1
				aparyTTime(xIdx)=0
			next
		
			xFlg = 0	'(0:初期値 1:出勤中 2:退勤)
			for xIdx = 0 to 95
				agstrTimeTbl(xIdx,1) = Trim(aparyTimeTbl(xIdx))
					
				if agstrTimeTbl(xIdx,1) = "1" then
					'出勤時間チェック
					if xFlg = 0 then
						xStime = cfGetTime(xIdx,agstrShiftTime,0)
						xFlg = 1
					end if
					'単価時間足し込み
					if apTemp(1,0)<>"0" then
						aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)=aparyTTime(cint(agstrTimeTbl(xIdx,0))-1)+1
					end if
				end if
				'退勤時間チェック
				if xFlg = 1 and (xIdx = 95 or agstrTimeTbl(xIdx,1) <> "1")  then
					if xIdx = 95 then
						xEtime = cfGetTime(0,agstrShiftTime,0)
					else
						xEtime = cfGetTime(xIdx,agstrShiftTime,0)
					end if
					xFlg = 2
				end if
				if xFlg = 2 then
					xRow = cfArrayCount(agstrHaichi,2)
					Redim preserve agstrHaichi(8,xRow)
					agstrHaichi(COL_SYAIN,xRow) = aplngSyainCd	'従業員CD
					agstrHaichi(COL_DATE,xRow) = apstrDay		'日付
					agstrHaichi(COL_TENPO,xRow) = aplngTenpoCd	'店舗CD
					agstrHaichi(COL_BUSYO,xRow) = aplngBusyoCd	'部署CD
					agstrHaichi(COL_KBN,xRow) = apintKinmKbn	'勤務区分
					agstrHaichi(COL_STIME,xRow) = xStime		'出勤時間
					agstrHaichi(COL_ETIME,xRow) = xEtime		'退勤時間
					agstrHaichi(COL_ROUDO,xRow) = 0				'労働時間(初期化)
					agstrHaichi(COL_KEIHI,xRow) = 0				'人件費(初期化)
					for xCol = 0 to TANKA_MAX - 1
						'人件費
						agstrHaichi(COL_KEIHI,xRow) = ccur(agstrHaichi(COL_KEIHI,xRow)) + ccur(aparyTTime(xCol)/4) * ccur(aparyTanka(xCol,0))
						agstrHaichi(COL_ROUDO,xRow) = ccur(agstrHaichi(COL_ROUDO,xRow)) + ccur(aparyTTime(xCol)/4)
					next
					'初期化----s
					xFlg = 0	
					for xCol = 0 to TANKA_MAX - 1
						aparyTTime(xCol)=0
					next
					'初期化----e
				end if
			next
		else
		'休み
			if apOuenFlg="0" or apintKinmKbn="" then
				xRow = cfArrayCount(agstrHaichi,2)
				Redim preserve agstrHaichi(8,xRow)	
				agstrHaichi(COL_SYAIN,xRow) = aplngSyainCd	'従業員CD
				agstrHaichi(COL_DATE,xRow) = apstrDay		'日付
				agstrHaichi(COL_TENPO,xRow) = aplngTenpoCd	'店舗CD
				agstrHaichi(COL_BUSYO,xRow) = aplngBusyoCd	'部署CD
				agstrHaichi(COL_KBN,xRow) = apintKinmKbn	'勤務区分
				agstrHaichi(COL_STIME,xRow) = "99:99"		'出勤時間
				agstrHaichi(COL_ETIME,xRow) = "99:99"		'退勤時間
				agstrHaichi(COL_ROUDO,xRow) = 0				'労働時間
				agstrHaichi(COL_KEIHI,xRow) = 0				'人件費
			end if
		end if
	next	
	
	afGetData = true	'戻値セット
	
end function

function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData()
'*  版数　　　: 001
'*  機能概要　: 更新
'*  引数　　　: 無
'*  戻り値　　: 無
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSyainCd	'従業員CD
Dim apstrDate
Dim xRow			'行番号
Dim xCnt


on error resume next

	afUpdData = false	'戻値初期化
	
	'データベース接続
	if Not(cfConnectDatabase()) then
		call asDispHTML(99)
		exit function
	end if

	objConn.BeginTrans	'トランザクション開始
	
	apstrSyainCd = 0
	apstrDate = ""
	'データ件数分繰り返す
	for xRow = 0 to cfArrayCount(agstrHaichi,2) - 1
		if apstrSyainCd <> agstrHaichi(COL_SYAIN,xRow) or apstrDate <> agstrHaichi(COL_DATE,xRow) Then
			xStr = "DELETE FROM E_人員配置F WHERE 企業CD = " & aglngKigyoCd & " " & _
			       "AND 店舗CD = " & agstrHaichi(COL_TENPO,xRow) & " " & _
			       "AND 部署CD = " & agstrHaichi(COL_BUSYO,xRow) & " " & _
			       "AND 社員CD = " & agstrHaichi(COL_SYAIN,xRow) & " " & _
			       "AND 年月日 = '" & agstrHaichi(COL_DATE,xRow) & "'"

			objConn.EXECUTE xStr,xCnt

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call cfCloseDatabase
				call asDispHTML(99)
				exit function
			else
				CALL csInsLog(1,xStr,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
	    end if
	    
	    if agstrHaichi(COL_KBN,xRow)<>"" then
			xStr = "INSERT INTO E_人員配置F (" & _
				   "企業CD,社員CD,年月日,店舗CD,部署CD,勤務区分,出勤時間,退勤時間,労働時間,人件費,ﾕｰｻﾞID,更新日付" & _
				   ") VALUES (" & _
				   aglngKigyoCd & "," & agstrHaichi(COL_SYAIN,xRow) & ",'" & _
				   agstrHaichi(COL_DATE,xRow) & "'," & agstrHaichi(COL_TENPO,xRow) & "," & _
				   agstrHaichi(COL_BUSYO,xRow) & "," & agstrHaichi(COL_KBN,xRow) & ",'" & _
				   agstrHaichi(COL_STIME,xRow) & "','" & agstrHaichi(COL_ETIME,xRow) & "'," & _
				   agstrHaichi(COL_ROUDO,xRow) & "," & agstrHaichi(COL_KEIHI,xRow) & ",'" & _
				   Session("LogonID") & "','" & cfSetDatetime & "')" 
				   
			objConn.EXECUTE xStr

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call cfCloseDatabase
				call asDispHTML(99)
				exit function
			else
				CALL csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if

			xStr = "UPDATE E_人員配置F SET " & _
				   "勤務区分 = " & agstrHaichi(COL_KBN,xRow) & "," & _
				   "ﾕｰｻﾞID = '" & Session("LogonID") & "'," & _
				   "更新日付 = '" & cfSetDatetime & "' " & _
				   "WHERE 企業CD = " & aglngKigyoCd & " " & _
				   "AND 社員CD = " & agstrHaichi(COL_SYAIN,xRow) & " " & _
				   "AND 年月日 = '" & agstrHaichi(COL_DATE,xRow) & "' " 
				   
			objConn.EXECUTE xStr

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call cfCloseDatabase
				call asDispHTML(99)
				exit function
			else
				CALL csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
		
		apstrSyainCd = agstrHaichi(COL_SYAIN,xRow)
		apstrDate = agstrHaichi(COL_DATE,xRow)	   
	next
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	
	call cfCloseDatabase
	
	afUpdData = true	'戻値セット
	
end function

Sub asDispHTML(apintCd)
'************************************************************************
'*  関数名　　: asDispHTML(apintCd)
'*  版数　　　: 001
'*  機能概要　: 表示時のHTML文作成
'*  引数　　　: apintCd :MSG種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg			'メッセージ
	
	select case cint(apintCd)
	case 1
		apstrMsg = "更新が正常に終了しました"
	case 2
		apstrMsg = "単価関連のマスタに必要なデータが存在しませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
<body onload="parent.fraCommand.location.href='command.asp';">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
</body>
</html>
<%
end sub

%>


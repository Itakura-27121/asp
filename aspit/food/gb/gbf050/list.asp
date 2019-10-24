<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="javacreate.asp"-->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/07 Ver 001 版数を001とする  by 山村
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

var subWin
function afOpenWindow()
{
	var url
	var option
	url = 'subwin.asp'

	option = 'width=140,height=180,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//-->
</script>
</head>

<%
'□□□□□□□□□□□　変数宣言　□□□□□□□□□□□
	Dim aglngKigyoCd		'企業CD
	Dim aglngTenpoCd		'店舗CD
	Dim agintTenpoCnt		'店舗数
	Dim agstrTenpoInf()		'店舗M
	Dim agintCnt			'検索データ(表示用)
	Dim agstrInf()			'検索データ件数
	Dim agstrToday			'本日度
	Dim	agstrMonth			'今月度
	Dim agstrKinmKbn(6)		'勤務区分名称
	Dim agstrSyainNm		'社員名称
	
	Dim agstrTanTime(3)		'単価開始時間
	Dim agstrChgTime		'日付切替時間
	Dim agstrRndSyukkin		'出勤丸め
	Dim agstrRndRest		'休憩丸め
	
	Dim agstrLastShime		'締F締日
	Dim agstrLastShimePA	'締F締日PA

'Rev 1.3.2
	Dim agintSyuseiKbn		'WEB修正区分(0:全員修正可,1:P/Aのみ修正可,2:全員修正不可)

'□□□□□□□□□□□　引継情報　□□□□□□□□□□□
	Dim agblnSelect			'検索条件
	Dim agstrDate			'検索日付
	Dim aglngSyainCd		'社員ｺｰﾄﾞ
	Dim agintTenpoKbn		'店舗区分
	Dim agintKintaiKbn		'勤怠修正区分
	
	call Main()

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")			'企業CD
	aglngTenpoCd = Request("selTenpo")			'店舗CD
	agblnSelect = cint(Request("selSearch"))	'検索条件
	aglngSyainCd = Request("txtSyainCd")		'社員CD
	agintTenpoKbn = Request("hidTenpoKbn")		'店舗区分
	agintKintaiKbn = Request("hidKintaiKbn")	'勤怠修正区分
	
	call asSetKinmuKbn	'勤務区分ｾｯﾄ
	select case agblnSelect 
	case 0 
	'日別入力
		agstrDate = cfFormatDate(Request("selYear"),Request("selMonth"),Request("selDay"))		
		if not(asGetSyainData()) then exit sub	'ﾃﾞｰﾀ取得
		call asEditHTML_DATE		'画面表示
	case 1
	'社員別入力
		agstrDate = Request("selYear") & "/" & right("0" & Request("selMonth"),2)		
		if not(asGetDateData()) then exit sub	'ﾃﾞｰﾀ取得
		call asEditHTML_SYAIN		'画面表示
	case 8,9
	'エラー入力＆日付跨ぎ入力
		if not(asGetErrorData()) then exit sub	'ﾃﾞｰﾀ取得
		call asEditHTML_ERROR
	end select
	
end sub
%>

<%
function asGetErrorData() 
'************************************************************************
'*  関数名　　: asGetErrorData()
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀ取得(エラーデータ)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/20 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/26 Rev 1.3.2 「修正区分」対応　By J.Yamaguchi
'************************************************************************
Dim apstrDateFrom      '検索開始日付
Dim apstrDateTo        '検索終了日付
Dim apintTemp
Dim apstrTemp()
Dim apstrSearch			'検索条件
Dim apCnt
Dim apintindex
Dim apKekka()
Dim apIdx

    asGetErrorData = False   '戻値初期
    
'Rev 1.3.2 2002/03/26 WEB修正区分追加
	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間,休憩時間,WEB修正区分 FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
 
	agstrChgTime = apstrTemp(1,0)
	agstrTanTime(0) = apstrTemp(2,0)
	agstrTanTime(1) = apstrTemp(3,0)
	agstrTanTime(2) = apstrTemp(4,0)
	agstrTanTime(3) = apstrTemp(5,0)
	agstrRndSyukkin = apstrTemp(6,0)
	agstrRndRest = apstrTemp(7,0)

'Rev 1.3.2 2002/03/26 WEB修正区分追加
	agintSyuseiKbn= apstrTemp(8,0)	'修正区分
	    
    '日別入力
    apstrDateFrom = Format(DateAdd("d", -7, agstrDate), "yyyy/mm/dd")    'ｼｽﾃﾑ日付1週間前
    apstrDateTo = Format(DateAdd("d", 6, agstrDate), "yyyy/mm/dd")       'ｼｽﾃﾑ日付1週間後
    'SQL
    apstrSearch = "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd
    xStr = "SELECT B_勤怠F.年月日,M_社員.社員CD,M_社員.氏名," & _
 		   "(CASE WHEN M_社員.社員区分=0 THEN '社' ELSE CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END) AS 社員区分," & _
           "(CASE WHEN 勤務区分 IS NULL THEN 2 ELSE 勤務区分 END) AS 勤区," & _
           "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
           "(CASE WHEN 単価1時間 IS NULL THEN 0 ELSE 単価1時間 END) AS 単価1時間," & _
           "(CASE WHEN 単価2時間 IS NULL THEN 0 ELSE 単価2時間 END) AS 単価2時間," & _
           "(CASE WHEN 単価3時間 IS NULL THEN 0 ELSE 単価3時間 END) AS 単価3時間," & _
           "(CASE WHEN 単価4時間 IS NULL THEN 0 ELSE 単価4時間 END) AS 単価4時間," & _
           "(CASE WHEN 実労働時間 IS NULL THEN 0 ELSE 実労働時間 END) AS 実労働時間," & _
           "休憩1時間,休憩2時間,休憩3時間, " & _
           "(CASE WHEN 新店舗開始日<=年月日 THEN 新店舗CD ELSE M_社員.店舗CD END) AS 店舗CD, " & _
           "(CASE WHEN 新店舗開始日<=年月日 THEN 新部署CD ELSE M_社員.部署CD END) AS 部署CD, "
	if aglngTenpoCd <> "NOSELECT" then
		xStr = xStr & _
			   "(CASE WHEN " & apstrSearch & " THEN 0 ELSE 1 END)  as 応援区分, " 
    else
		xStr = xStr & "0 AS 応援区分, "
	end if
		xStr = xStr & "M_社員.社員区分 " & _
	       "FROM B_勤怠F INNER JOIN M_社員 " & _
           "ON M_社員.社員CD = B_勤怠F.社員CD AND M_社員.企業CD = B_勤怠F.企業CD " & _
           "WHERE M_社員.企業CD = " & aglngKigyoCD & " "
           
           '2002/09/19 追加 miyagi
           if agblnSelect = 9 then
           'エラー時
				xStr = xStr & "AND 実労働時間 <= 0 " & _
							  "AND (勤務区分 = 0 OR 勤務区分 = 1) "
           else
           '日付跨ぎ時
				xStr = xStr & "AND 実労働時間 > 0 " & _
							  "AND ((出勤時間 >= 退勤時間 and (出勤時間 <= '" & agstrChgTime & "' or 退勤時間 >= '" & agstrChgTime & "')) or " & _
							  "(出勤時間 < 退勤時間 and 出勤時間 <= '" & agstrChgTime & "' and 退勤時間 >='" & agstrChgTime & "')) " & _
							  "AND 年月日 > CASE WHEN M_社員.社員区分 = 0 THEN '" & REQUEST("hidShimeDay") & "' ELSE '" & REQUEST("hidShimeDayPA") & "' END " 
           end if
	
	if aglngTenpoCd <> "NOSELECT" then
	'店舗選択時   
		xStr = xStr & "AND (B_勤怠F.店舗CD = " & aglngTenpoCd & " OR (M_社員.応援区分=1 AND (入力店舗CD = " & aglngTenpoCd & " OR 入力店舗CD IS NULL))) " 
	end if
    if aglngSyainCd <> "" then
    '社員ｺｰﾄﾞ検索時
		xStr = xStr & "AND (M_社員.社員CD = " & aglngSyainCd & ") " 
    end if
        
    xStr = xStr & "ORDER BY M_社員.応援区分,B_勤怠F.年月日,M_社員.社員CD"

    '社員M検索
	select case cfMkArraySearchData(xStr,agintCnt,apKekka,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(3)

		exit function
	case SQL_SUCCESS
		if agintTenpoKbn = 0 and agintKintaiKbn = 1 then	'店舗起動時＆勤怠修正区分=１
			for apintindex = 0 to ubound(apKekka,2)
				if apKekka(3,apintindex) <> "社" then
					apCnt = apCnt + 1
					redim preserve agstrInf(ubound(apKekka),apCnt-1)
					for apIdx = 0 to ubound(apKekka)
						agstrInf(apIdx,apCnt-1) = apKekka(apIdx,apintindex)
					next
				end if
			next
			if apCnt = 0 then
				call asDisplayMsg(4)
				exit function
			end if
			agintCnt = apCnt
		else
			redim agstrInf(ubound(apKekka),ubound(apKekka,2))
			for apintindex = 0 to ubound(apKekka,2)
				for apIdx = 0 to ubound(apKekka)
					agstrInf(apIdx,apintindex) = apKekka(apIdx,apintindex)
				next
			next
		end if
	end select
	
	if aglngSyainCd <> "" then
		agstrSyainNm = agstrInf(2,0)	'社員名称
	end if
	
	asGetErrorData = true	'戻値設定  
    
End Function
%>

<%
function asGetDateData() 
'************************************************************************
'*  関数名　　: asGetDateData()
'*  版数　　　: 2.0.0
'*  機能概要　: 表示ﾃﾞｰﾀ取得(社員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/26 Rev 1.3.2 「修正区分」対応　By J.Yamaguchi
'************************************************************************
Dim apstrDateFrom		'検索開始日付
Dim apstrDateTo			'検索終了日付
Dim apstrStartDay		'入力月度開始日
Dim apstrEndDay			'入力月度終了日
Dim apintTemp			'Temp変数
Dim apstrTemp()			'Temp配列
Dim apstrTempDay		'Temp日付(ﾙｰﾌﾟ用)
Dim apstrEnd			'表示最終日付
Dim	apstrSDay			'新店開始日
Dim aplngNewTenpo		'新店舗CD
Dim	aplngOldTenpo		'旧店舗CD
Dim aplngNewBusyo		'新部署CD
Dim	aplngOldBusyo		'旧部署CD
Dim apintOuenKbn
Dim xIdx				'ｶｳﾝﾀ
Dim xIdx2				'ｶｳﾝﾀ
Dim apblnFlg
Dim aplngTenpo
Dim apstrSearch			'検索条件
Dim apstrSyaiKbn		'社員区分
Dim apintindex
Dim apCnt

    asGetDateData = False   '戻値初期化


	
'Rev 1.3.2 2002/03/26 WEB修正区分追加
'	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間,休憩時間,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	xStr = "SELECT (CASE WHEN 社員区分=0 THEN 締日 ELSE 締日PA END)," & _
	       "日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間,出勤時間,休憩時間," & _
	       "(CASE WHEN 社員区分=0 THEN 月度ﾌﾗｸﾞ ELSE 月度ﾌﾗｸﾞPA END), " & _
	       "(CASE WHEN 社員区分=0 THEN 締年月度 ELSE 締年月度PA END),社員区分,WEB修正区分 " & _
	       "FROM (M_勤怠基本 INNER JOIN M_社員 ON M_社員.企業CD = M_勤怠基本.企業CD) " & _
	       "LEFT JOIN B_勤怠締F ON B_勤怠締F.企業CD = M_勤怠基本.企業CD " & _
	       "WHERE M_勤怠基本.企業CD = " & aglngKigyoCd & " AND 社員CD = " & aglngSyainCd

	       
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
 
	agstrChgTime = apstrTemp(1,0)		'日付切替時刻
	agstrTanTime(0) = apstrTemp(2,0)	'単価1開始時間
	agstrTanTime(1) = apstrTemp(3,0)	'単価2開始時間
	agstrTanTime(2) = apstrTemp(4,0)	'単価3開始時間
	agstrTanTime(3) = apstrTemp(5,0)	'単価4開始時間
	agstrRndSyukkin = apstrTemp(6,0)	'出勤時間
	agstrRndRest = apstrTemp(7,0)		'休憩時間
	apstrSyaiKbn = apstrTemp(10,0)		'社員区分
	
	if cint(agintTenpoKbn) = 0 and cint(agintKintaiKbn) = 1 and cint(apstrSyaiKbn) = 0 then	'店舗起動時＆勤怠修正区分=１＆社員
		call asDisplayMsg(4)
		exit function
	end if
	
'Rev 1.3.2 2002/03/26 WEB修正区分追加
	agintSyuseiKbn = apstrTemp(11,0)	'修正区分


	if isNull(apstrTemp(9,0)) or apstrTemp(9,0)="" then		
		 apstrTemp(9,0)="1900/01"		'最終締日(月度）
	end if

    call csGetGetudoDate(agstrDate,cint(apstrTemp(0,0)),cint(apstrTemp(8,0)),apstrStartDay,apstrEndDay)			'月度開始日･終了日取得
    call csGetGetudoDate(apstrTemp(9,0),cint(apstrTemp(0,0)),cint(apstrTemp(8,0)),apstrTempDay,agstrLastShime)	'月度開始日･終了日取得(最終締月度)
	agstrLastShimePA = agstrLastShime
    
    call csGetTodayDate(now,agstrChgTime,agstrToday)	'当日度取得
    apstrDateFrom = Format(DateAdd("d", -7, apstrStartDay), "yyyy/mm/dd")       '入力月度の1週間前
    apstrDateTo = Format(DateAdd("d", 7, apstrEndDay), "yyyy/mm/dd")            '入力月度の1週間後
	
	erase apstrTemp
	xStr = "SELECT 新店舗開始日,店舗CD,部署CD,新店舗CD,新部署CD,氏名,応援区分 " & _
		   "FROM M_社員 WHERE 企業CD = " & aglngKigyoCd & " AND 社員CD = " & aglngSyainCd & " " 
	if aglngTenpoCd<>"NOSELECT" then
		xStr = xStr & "AND ((CASE WHEN 新店舗開始日<='" & Format(apstrDateTo, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd & _
				      "OR (CASE WHEN 新店舗開始日>'" & Format(apstrDateFrom, "yyyy/mm/dd") & "' THEN M_社員.店舗CD ELSE 新店舗CD END) = " & aglngTenpoCd & ") " 
	end if

		   
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
	    if cstr(Session("WK_ComType"))= con_tenpo and agintSyuseiKbn = "1" then
			call asDisplayMsg(4)
		else
			call asDisplayMsg(1)
		end if
		exit function
	case SQL_SUCCESS
	'成功
		if isnull(apstrTemp(0,0)) or apstrTemp(0,0)="" then
			apstrSDay="9999/99/99"
		else
			apstrSDay = apstrTemp(0,0)		'新店開始日
		end if
		aplngNewTenpo = apstrTemp(3,0)		'新店舗CD
		aplngOldTenpo = apstrTemp(1,0)		'旧店舗CD
		aplngNewBusyo = apstrTemp(4,0)		'新部署CD
		aplngOldBusyo = apstrTemp(2,0)		'旧部署CD
		agstrSyainNm = apstrTemp(5,0)		'氏名
		apintOuenKbn = apstrTemp(6,0)		'応援区分
	end select

    apstrTempDay = apstrStartDay
    '最終日付取得
    If Format(Now, "yyyy/mm/dd") < apstrEndDay Then
        apstrEnd = Format(agstrToday, "yyyy/mm/dd")
    Else
        apstrEnd = apstrEndDay
    End If
    
    if aglngTenpoCd<>"NOSELECT" then
		if clng(aplngOldTenpo) = clng(aglngTenpoCd) then
			if apstrSDay<>"9999/99/99" then
				if apstrEnd >= Format(Dateadd("d",7,apstrSDay),"yyyy/mm/dd") then
					apstrEnd = Format(Dateadd("d",6,apstrSDay),"yyyy/mm/dd")
				end if
			end if
		else
			if apstrTempDay < Format(Dateadd("d",-7,apstrSDay),"yyyy/mm/dd") then
				apstrTempDay = Format(Dateadd("d",-7,apstrSDay),"yyyy/mm/dd")
			end if
		end if
	end if

	erase apstrTemp 
    '社員別入力
    '社員M検索SQL
    apstrSearch = "(CASE WHEN 新店舗開始日<=年月日 THEN 新店舗CD ELSE M_社員.店舗CD END) =勤怠.店舗CD "
    xStr = "SELECT M_社員.社員CD,年月日," & _
           "勤務区分,出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間," & _
           "休憩3開始時間,休憩3終了時間,単価1時間,単価2時間,単価3時間,単価4時間,実労働時間," & _
           "休憩1時間,休憩2時間,休憩3時間, " & _
           "勤怠.店舗CD,勤怠.部署CD,0 AS 応援 " & _
           ",M_社員.社員区分 " & _
           "FROM M_社員 LEFT JOIN " & _
           "(SELECT * FROM B_勤怠F " & _
           "WHERE 年月日 BETWEEN '" & apstrStartDay & "' AND '" & apstrEndDay & "') AS 勤怠 " & _
           "ON M_社員.社員CD = 勤怠.社員CD AND M_社員.企業CD = 勤怠.企業CD " & _
           "WHERE M_社員.企業CD = " & aglngKigyoCD & " " & _
           "AND 入社年月日 <= '" & apstrDateTo & "' " & _
           "AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') " & _
		   "AND (M_社員.社員CD = " & aglngSyainCd & ") " 
' 	if aglngTenpoCd <> "NOSELECT" then
'		xStr = xStr & _
'			   "AND (勤怠.店舗CD =" & aglngTenpoCd & " OR 入力店舗CD = " & aglngTenpoCd & " OR 入力店舗CD IS NULL) "
'   end if
		xStr = xStr & _	
	       "ORDER BY 勤怠.年月日"
        
    '社員M検索
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agstrSyainNm=""
		call asDisplayMsg(1)
		exit function
	end select
	
    agintCnt = 0
    
    '必要日付分ﾙｰﾌﾟ
    
    if apstrTempDay > apstrEnd then
		call asDisplayMsg(1)
		exit function
	end if
    Do Until apstrTempDay > apstrEnd
		ReDim Preserve agstrInf(23, agintCnt)
		apblnFlg=true
		agstrInf(21, agintCnt) = apstrTempDay       '年月日
		agstrInf(0, agintCnt) = Datepart("d",apstrTempDay) '日付
		agstrInf(1, agintCnt) = Format(apstrTempDay,"aaa")              '曜日
		agstrInf(2, agintCnt) = 2				'仮勤務区分
		agstrInf(11, agintCnt) = 0              '単価1時間
		agstrInf(12, agintCnt) = 0              '単価2時間
		agstrInf(13, agintCnt) = 0              '単価3時間
		agstrInf(14, agintCnt) = 0              '単価4時間
		agstrInf(15, agintCnt) = 0              '実労働時間
		agstrInf(16, agintCnt) = 0              '休憩1時間
		agstrInf(17, agintCnt) = 0              '休憩2時間
		agstrInf(18, agintCnt) = 0              '休憩3時間
		if aglngTenpoCd<>"NOSELECT" then		'応援区分
			If apstrTempDay < apstrSDay Then
				if clng(aplngOldTenpo)=clng(aglngTenpoCd) then
					agstrInf(22, agintCnt)=0
				else
					agstrInf(22, agintCnt)=1
				end if
			else
				if clng(aplngNewTenpo)=clng(aglngTenpoCd) then
					agstrInf(22, agintCnt)=0
				else
					agstrInf(22, agintCnt)=1
				end if
			end if
		end if
		If apstrTempDay < apstrSDay Then
		    agstrInf(19, agintCnt) = aplngOldTenpo    '店舗CD
		    agstrInf(20, agintCnt) = aplngOldBusyo    '部署CD
		Else
		    agstrInf(19, agintCnt) = aplngNewTenpo   '新店舗CD
		    agstrInf(20, agintCnt) = aplngNewBusyo    '新部署CD
		End If
		xIdx = 0
		Do Until xIdx >= apintTemp
		    '年月日比較
		    If apstrTemp(1, xIdx) = apstrTempDay Then
		        For xIdx2 = 2 To 18
		            '勤怠ﾃﾞｰﾀｾｯﾄ
		            agstrInf(xIdx2, agintCnt) = apstrTemp(xIdx2, xIdx)
		        Next
		        Exit Do
		    End If
		    xIdx = xIdx + 1
		Loop
		agstrInf(23, agintCnt) = apstrSyaiKbn		'社員区分
		agintCnt = agintCnt + 1
        apstrTempDay = Format(DateAdd("d", 1, apstrTempDay), "yyyy/mm/dd")  '日付ｱｯﾌﾟ
    Loop
	
	asGetDateData = true	'戻値設定  
    
End Function
%>
<%
function asGetSyainData() 
'************************************************************************
'*  関数名　　: asGetSyainData()
'*  版数　　　: 2.0.0
'*  機能概要　: 表示ﾃﾞｰﾀ取得(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/26 Rev 1.3.2 「修正区分」対応　By J.Yamaguchi
'************************************************************************
Dim apstrDateFrom      '検索開始日付
Dim apstrDateTo        '検索終了日付
Dim apintTemp
Dim apstrTemp()
Dim apstrSearch			'検索条件
Dim apstrShimeM
Dim apstrShimeMPA
Dim apintShimeD
Dim apintShimeDPA
Dim apblnFlg
Dim apblnFlgPA
Dim apstrTempDay
Dim apintindex
Dim apCnt
Dim apKekka()
Dim apIdx
    
    asGetSyainData = False   '戻値初期
    
'Rev 1.3.2 2002/03/26 WEB修正区分追加
	xStr = "SELECT 締日,日付切替時刻,単価1開始時間,単価2開始時間,単価3開始時間," & _
	       "単価4開始時間,出勤時間,休憩時間,締日PA,月度ﾌﾗｸﾞ,月度ﾌﾗｸﾞPA,WEB修正区分 " & _
	       "FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
	
	apintShimeD = apstrTemp(0,0)
	apintShimeDPA = apstrTemp(8,0)
	apblnFlg = apstrTemp(9,0)
	apblnFlgPA = apstrTemp(10,0)
 
	agstrChgTime = apstrTemp(1,0)
	agstrTanTime(0) = apstrTemp(2,0)
	agstrTanTime(1) = apstrTemp(3,0)
	agstrTanTime(2) = apstrTemp(4,0)
	agstrTanTime(3) = apstrTemp(5,0)
	agstrRndSyukkin = apstrTemp(6,0)
	agstrRndRest = apstrTemp(7,0)

'Rev 1.3.2 2002/03/26 WEB修正区分追加
	agintSyuseiKbn = apstrTemp(11,0)	'WEB修正区分 Rev 1.3.2
	
	xStr = "SELECT 締年月度,締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_SUCCESS
		if Isnull(apstrTemp(0,0)) or apstrTemp(0,0)="" then
			apstrTemp(0,0)="1900/01"
		end if
		if Isnull(apstrTemp(1,0)) or apstrTemp(1,0)="" then
			apstrTemp(1,0)="1900/01"
		end if
		apstrShimeM = apstrTemp(0,0)
		apstrShimeMPA = apstrTemp(1,0)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		apstrShimeM = "1900/01"
		apstrShimeMPA = "1900/01"
	end select

    call csGetGetudoDate(apstrShimeM,cint(apintShimeD),cint(apblnFlg),apstrTempDay,agstrLastShime)			'月度開始日･終了日取得
    call csGetGetudoDate(apstrShimeMPA,cint(apintShimeDPA),cint(apblnFlgPA),apstrTempDay,agstrLastShimePA)	'月度開始日･終了日取得(最終締月度)
	
    
    '日別入力
    apstrDateFrom = Format(DateAdd("d", -7, agstrDate), "yyyy/mm/dd")    'ｼｽﾃﾑ日付1週間前
    apstrDateTo = Format(DateAdd("d", 7, agstrDate), "yyyy/mm/dd")       'ｼｽﾃﾑ日付1週間後
    'SQL
    apstrSearch = "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd
    xStr = "SELECT M_社員.社員CD,M_社員.氏名," & _
 		   "(CASE WHEN M_社員.社員区分=0 THEN '社' ELSE CASE WHEN M_社員.社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END) AS 社員区分," & _
           "(CASE WHEN 勤務区分 IS NULL THEN 2 ELSE 勤務区分 END) AS 勤区," & _
           "出勤時間,退勤時間,休憩1開始時間,休憩1終了時間,休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間," & _
           "(CASE WHEN 単価1時間 IS NULL THEN 0 ELSE 単価1時間 END) AS 単価1時間," & _
           "(CASE WHEN 単価2時間 IS NULL THEN 0 ELSE 単価2時間 END) AS 単価2時間," & _
           "(CASE WHEN 単価3時間 IS NULL THEN 0 ELSE 単価3時間 END) AS 単価3時間," & _
           "(CASE WHEN 単価4時間 IS NULL THEN 0 ELSE 単価4時間 END) AS 単価4時間," & _
           "(CASE WHEN 実労働時間 IS NULL THEN 0 ELSE 実労働時間 END) AS 実労働時間," & _
           "(CASE WHEN 休憩1時間 IS NULL THEN 0 ELSE 休憩1時間 END) AS 休憩1時間," & _
           "(CASE WHEN 休憩2時間 IS NULL THEN 0 ELSE 休憩2時間 END) AS 休憩2時間," & _
           "(CASE WHEN 休憩3時間 IS NULL THEN 0 ELSE 休憩3時間 END) AS 休憩3時間," & _
           "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) AS 店舗CD, " & _
           "(CASE WHEN 新店舗開始日<='" & Format(agstrDate, "yyyy/mm/dd") & "' THEN 新部署CD ELSE M_社員.部署CD END) AS 部署CD, "
	if aglngTenpoCd <> "NOSELECT" then
		xStr = xStr & _
			   "(CASE WHEN " & apstrSearch & " THEN 0 ELSE 1 END)  as 応援," & _
			   "M_社員.社員区分," & _
		       "(CASE WHEN " & apstrSearch & " THEN	RIGHT('00000000' + CONVERT(varchar,M_社員.社員CD),8) ELSE M_社員.カナ氏名 END) AS 社員," & _
		       "(CASE WHEN " & apstrSearch & " THEN	(CONVERT(varchar,M_社員.社員区分) + RIGHT('0000' + CONVERT(varchar,M_社員.部署CD),4)) ELSE '99999' END) AS ソート,入力店舗CD " 
    else
		xStr = xStr & "0 AS 応援," & _
			   "M_社員.社員区分," & _
		       "M_社員.カナ氏名 as 社員,(CONVERT(varchar,M_社員.社員区分) + RIGHT('0000' + CONVERT(varchar,M_社員.店舗CD),4) + RIGHT('0000' + CONVERT(varchar,M_社員.部署CD),4)) AS ソート "
	end if
		xStr = xStr & _
	       "FROM M_社員 LEFT JOIN " & _
           "(SELECT * FROM B_勤怠F " & _
           "WHERE 年月日='" & agstrDate & "') AS 勤怠 " & _
           "ON M_社員.社員CD = 勤怠.社員CD AND M_社員.企業CD = 勤怠.企業CD " & _
           "WHERE M_社員.企業CD = " & aglngKigyoCD & " " & _
           "AND 入社年月日 <= '" & apstrDateTo & "' " & _
           "AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='') "
    if aglngSyainCd <> "" then
    '社員ｺｰﾄﾞ検索時
		xStr = xStr & "AND M_社員.社員CD = " & aglngSyainCd & " "
    end if
	'店舗選択時 
	if aglngTenpoCd <> "NOSELECT" then
		xStr = xStr & "AND ((CASE WHEN 新店舗開始日<='" & Format(apstrDateTo, "yyyy/mm/dd") & "' THEN 新店舗CD ELSE M_社員.店舗CD END) = " & aglngTenpoCd & _
				      "OR ((CASE WHEN 新店舗開始日>'" & Format(apstrDateFrom, "yyyy/mm/dd") & "' THEN M_社員.店舗CD ELSE 新店舗CD END) = " & aglngTenpoCd & ")" & _
				      " OR (M_社員.応援区分=1 AND (入力店舗CD = " & aglngTenpoCd & " OR 入力店舗CD IS NULL))) "
	end if
	
	select case cint(Request("selKintai"))
	case 0
		xStr = xStr & "AND NOT(勤怠.店舗CD IS NULL OR 勤怠.勤務区分 = 2) "
	case 1
		xStr = xStr & "AND (勤怠.店舗CD IS NULL OR 勤怠.勤務区分 = 2) "
	end select	
	
	xStr = xStr & "ORDER BY 応援,ソート,社員"	
        
    '社員M検索
	select case cfMkArraySearchData(xStr,agintCnt,apKekka,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
		if agintTenpoKbn = 0 and agintKintaiKbn = 1 then	'店舗起動時＆勤怠修正区分=１
			for apintindex = 0 to ubound(apKekka,2)
				if apKekka(2,apintindex) <> "社" then
					apCnt = apCnt + 1
					redim preserve agstrInf(ubound(apKekka),apCnt-1)
					for apIdx = 0 to ubound(apKekka)
						agstrInf(apIdx,apCnt-1) = apKekka(apIdx,apintindex)
					next
				end if
			next
			if apCnt = 0 then
				call asDisplayMsg(4)
				exit function
			end if
			agintCnt = apCnt
		else
			redim agstrInf(ubound(apKekka),ubound(apKekka,2))
			for apintindex = 0 to ubound(apKekka,2)
				for apIdx = 0 to ubound(apKekka)
					agstrInf(apIdx,apintindex) = apKekka(apIdx,apintindex)
				next
			next
		end if
	end select
	
	if aglngSyainCd <> "" then
		agstrSyainNm = agstrInf(1,0)	'社員名称
	end if
	asGetSyainData = true	'戻値設定  
    
End Function
%>

<%
Sub asEditHTML_ERROR()
'************************************************************************
'*  関数名　　: asEditHTML_ERROR 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(エラーデータ)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/20 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintWidth	'ﾃｰﾌﾞﾙｾﾙ幅
Dim apintWidth2	'ﾃｰﾌﾞﾙｾﾙ幅2
Const KIRIAGE = 0
Const KIRISUTE = 1
Dim apstrTextPty		'ﾃｰﾌﾞﾙﾌﾟﾛﾊﾟﾃｨ

Dim apstrJava
	if agintCnt > 1 then 
		apstrJava="[0]"
	else
		apstrJava=""
	end if
%>

<body onload="afOnloadJava(0);" onunload="asWindowChk();">
	<center>
	<table width="778px" border="0" height="100%">
	<tr height="46px"><td>
		<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1;top: 5px;">
		<table width="755px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="8%"><font color=white>年月</font></td>
			<td nowrap width="11%"><font color=white>従業員コード</font></td>
			<td nowrap width="2%" rowspan=2><font color=white>従<br>区</font></td>
			<td nowrap width="6%" rowspan=2><a href="javascript:afOpenWindow();"><font color=yellow>勤務<br>区分</font></a></td>
			<td nowrap width="6%" rowspan=2><font color=white>出勤</font></td>
			<td nowrap width="6%" rowspan=2><font color=white>退勤</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩①</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩②</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩③</font></td>
			<td nowrap width="20%" colspan=4><font color=white>単価時間</font></td>
			<td nowrap width="5%" rowspan=2><font color=white>実労<br>時間</font></td></tr>
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="8%"><font color=white>日付</font></td>
			<td nowrap width="11%"><font color=white>氏名</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="5%"><font color=white>①</font></td>
			<td nowrap width="5%"><font color=white>②</font></td>
			<td nowrap width="5%"><font color=white>③</font></td>
			<td nowrap width="5%"><font color=white>④</font></td></tr>
		</table></div></td></tr>
	<tr><td>
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 45px;">
		<table width="755px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<form name="frmUpdate" method="post" action="update.asp" target="_self">
		<!--明細部-->
<%	'データの数分ﾙｰﾌﾟ
	for apintIdx=0 to agintCnt-1

		apstrTextPty = "text"

'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi Begin
		'修正区分
		'店舗起動時、修正区分が(1:店舗修正不可）の時、社員は出力しない
		if cstr(Session("WK_ComType"))= con_tenpo then
			select case agintSyuseiKbn
			case "1" 
				if cint(agstrInf(24,apintIdx)) = 0 then
					apstrTextPty = "hidden"
				end if
			case "2"
				apstrTextPty = "hidden"
			end select
		end if

'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi End
	
		if cint(agstrInf(23,apintIdx))=1 then
		%>
		<tr align="left" nowrap bgcolor=Khaki><%
		else%>
		<tr align="left" nowrap bgcolor=<% = WORK_TABLE_FIELD %>><%
		end if%>
			<td nowrap align="left" width="8%" rowspan="2"><%=left(agstrInf(0,apintIdx),7)%><br><%=right(agstrInf(0,apintIdx),2)%>日(<%=Format(agstrInf(0,apintIdx),"aaa")%>)
				<input type="hidden" name="hidWorkDate" value="<%=agstrInf(0,apintIdx)%>">
				<input type="hidden" name="hidOuenFlg" value="<%=agstrInf(23,apintIdx)%>"></td>
			<td width="11%" align="right"><%=agstrInf(1,apintIdx)%>
				<input type="hidden" name="hidSyainCd" value="<%=agstrInf(1,apintIdx)%>"></td>
			<td nowrap align="center" rowspan="2" width="2%"><%=agstrInf(3,apintIdx)%></td>
			<td nowrap width="6%" rowspan="2"><input type="<%=apstrTextPty%>" name="txtKinmKbn" style="width:13px; text-align:right" onblur="afKinmuKbn(this.value,<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;"
					   value="<%=agstrInf(4,apintIdx)%>" maxlength="1" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"><font id="idKbn"><%=agstrKinmKbn(cint(agstrInf(4,apintIdx)))%></font>
				<input type="hidden" name="hidKinmKbn" value="<%=agstrInf(4,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(5,apintIdx)%>
				<% end if %>

				<input type="<%=apstrTextPty%>" name="txtSyukkin" style="width:100%" value="<%=agstrInf(5,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRIAGE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidSyainKbn" value="<%=agstrInf(24,apintIdx)%>">
				<input type="hidden" name="hidSyukkin" value="<%=agstrInf(5,apintIdx)%>">
				<input type="hidden" name="hidWork" value="<%=agstrInf(17,apintIdx)%>">
				<input type="hidden" name="hidTan1" value="<%=agstrInf(13,apintIdx)%>">
				<input type="hidden" name="hidTan2" value="<%=agstrInf(14,apintIdx)%>">
				<input type="hidden" name="hidTan3" value="<%=agstrInf(15,apintIdx)%>">
				<input type="hidden" name="hidTan4" value="<%=agstrInf(16,apintIdx)%>">
				<input type="hidden" name="hidRest1" value="<%=agstrInf(18,apintIdx)%>">
				<input type="hidden" name="hidRest2" value="<%=agstrInf(19,apintIdx)%>">
				<input type="hidden" name="hidRest3" value="<%=agstrInf(20,apintIdx)%>">
				<input type="hidden" name="hidTenpoCd" value="<%=agstrInf(21,apintIdx)%>">
				<input type="hidden" name="hidBusyoCd" value="<%=agstrInf(22,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(6,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" name="txtTaikin" style="width:100%" value="<%=agstrInf(6,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRISUTE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidTaikin" value="<%=agstrInf(6,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(7,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" name="txtRest1S" style="width:100%" value="<%=agstrInf(7,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest1S" value="<%=agstrInf(7,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(8,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" name="txtRest1E" style="width:100%" value="<%=agstrInf(8,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest1E" value="<%=agstrInf(8,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(9,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" name="txtRest2S" style="width:100%" value="<%=agstrInf(9,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest2S" value="<%=agstrInf(9,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(10,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" name="txtRest2E" style="width:100%" value="<%=agstrInf(10,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest2E" value="<%=agstrInf(10,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(11,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" name="txtRest3S" style="width:100%" value="<%=agstrInf(11,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest3S" value="<%=agstrInf(11,apintIdx)%>"></td>
			<td nowrap width="6%" rowspan="2">
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(12,apintIdx)%>
				<% end if %>
				<input type="<%=apstrTextPty%>" name="txtRest3E" style="width:100%" value="<%=agstrInf(12,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest3E" value="<%=agstrInf(12,apintIdx)%>"></td>
		<%	if agstrInf(13,apintIdx)=0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka1" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idTanka1" rowspan="2"><%=FormatNumber(agstrInf(13,apintIdx),2,-1,0,-1)%></td>
		<%	end if	
			if agstrInf(14,apintIdx)=0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka2" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idTanka2" rowspan="2"><%=FormatNumber(agstrInf(14,apintIdx),2,-1,0,-1)%></td>
		<%	end if	
			if agstrInf(15,apintIdx)=0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka3" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idTanka3" rowspan="2"><%=FormatNumber(agstrInf(15,apintIdx),2,-1,0,-1)%></td>
		<%	end if	
			if agstrInf(16,apintIdx)=0 then		
		%>			<td nowrap align="right" width="5%" id="idTanka4" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idTanka4" rowspan="2"><%=FormatNumber(agstrInf(16,apintIdx),2,-1,0,-1)%></td>
		<%	end if	
			if agstrInf(17,apintIdx)=0 then		
		%>			<td nowrap align="right" width="5%" id="idJitudo" rowspan="2">&nbsp;</td>
		<%	else
		%>			<td nowrap align="right" width="5%" id="idJitudo" rowspan="2"><%=FormatNumber(agstrInf(17,apintIdx),2,-1,0,-1)%></td>
		<%	end if	
%>		</tr><%
		if cint(agstrInf(23,apintIdx))=1 then
		%>
		<tr align="left" nowrap bgcolor=Khaki><%
		else%>
		<tr align="left" nowrap bgcolor=<% = WORK_TABLE_FIELD %>><%
		end if%>
			<td align="left"><%=agstrInf(2,apintIdx)%></td></tr>
		
<%	next	%>
			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
			<input type="hidden" name="hidKirikaeTime" value="<%=agstrChgTime%>">
			<input type="hidden" name="hidMatagari" value="0">
		</form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidLine">
			<input type="hidden" name="hidCommandPhase" value="1"></form>
		</table></div></td></tr>
	</table></center>
<% call asEditJAVA %>
</body>

</html>

<%
end sub
%>

<%
Sub asEditHTML_DATE()
'************************************************************************
'*  関数名　　: asEditHTML_DATE 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(日別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx 
Dim apstrJava
	if agintCnt > 1 then 
		apstrJava="[0]"
	else
		apstrJava=""
	end if
%>

<body onload="afOnloadJava(1);" onunload="asWindowChk();">
	<center>
	<table width="778px" border="0" height="100%">
	<tr height="76px"><td>
		<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1; top: 5px;">
		<table width="755px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<tr align="center">
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_FIELD %> align="center" >
				<input type="button" name="btnKeisan" value="再計算" style="height:22px;width:95%" 
				 onclick="parent.fraCommand.ShowWaitWindow(1);afSaikeisan(frmCommand.hidLine.value);afCountSyukkin();afTimeKeisan();parent.fraCommand.asWinClose();"></td>
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>出勤人数</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idSu"></td>
			<td nowrap width="7%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>エラー</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idErr"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>合計</font></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価①</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan1"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価②</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan2"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価③</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan3"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価④</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan4"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>実働</font></td>
			<td nowrap width="7%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idWork"></td></tr>
		</table>
		<table width="755px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<!--ヘッダー部-->
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="8%" rowspan=2><font color=white>従業員<br>コード</font></td>
			<td nowrap width="11%" rowspan=2><font color=white>氏名</font></td>
			<td nowrap width="2%" rowspan=2><font color=white>従<br>区</font></td>
			<td nowrap width="6%" rowspan=2><a href="javascript:afOpenWindow();"><font color=yellow>勤務<br>区分</font></a></td>
			<td nowrap width="6%" rowspan=2><font color=white>出勤</font></td>
			<td nowrap width="6%" rowspan=2><font color=white>退勤</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩①</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩②</font></td>
			<td nowrap width="12%" colspan=2><font color=white>休憩③</font></td>
			<td nowrap width="20%" colspan=4><font color=white>単価時間</font></td>
			<td nowrap width="5%" rowspan=2><font color=white>実労<br>時間</font></td></tr>
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>開始</font></td>
			<td nowrap width="6%"><font color=white>終了</font></td>
			<td nowrap width="5%"><font color=white>①</font></td>
			<td nowrap width="5%"><font color=white>②</font></td>
			<td nowrap width="5%"><font color=white>③</font></td>
			<td nowrap width="5%"><font color=white>④</font></td></tr>
		</table></div></td></tr>
<%	
	call asCommonHTML

end sub
%>

<%
Sub asEditHTML_SYAIN()
'************************************************************************
'*  関数名　　: asEditHTML_SYAIN 
'*  版数　　　: 001
'*  機能概要　: HTML文作成(社員別)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx 
Dim apstrJava
	if agintCnt > 1 then 
		apstrJava="[0]"
	else
		apstrJava=""
	end if
%>

<body onload="afOnloadJava(1);" onunload="asWindowChk();">
	<center>
	<table width="778px" border="0" height="100%">
	<tr height="76px"><td>
		<div id="Layer_Top" style="position:absolute; width:100%; height:100%; z-index:1;top: 5px;">
		<table width="755px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<tr align="center">
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_FIELD %> align="center" >
				<input type="button" name="btnKeisan" value="再計算" style="height:22px;width:95%" 
				 onclick="parent.fraCommand.ShowWaitWindow(1);afSaikeisan(frmCommand.hidLine.value);afCountSyukkin();afTimeKeisan();parent.fraCommand.asWinClose();"></td>
			<td nowrap width="8%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>出勤日数</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idSu"></td>
			<td nowrap width="7%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>エラー</font></td>
			<td nowrap width="5%"bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idErr"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>合計</font></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価①</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan1"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価②</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan2"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価③</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan3"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>単価④</font></td>
			<td nowrap width="6%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idTan4"></td>
			<td nowrap width="6%"bgcolor=<% = WORK_TABLE_TITLE %>><font color=white>実働</font></td>
			<td nowrap width="7%" bgcolor=<% = WORK_TABLE_FIELD %> align="right" id="idWork">
			<input type="hidden" name="hidKirikaeTime" value="<%=agstrChgTime%>">
			<input type="hidden" name="hidMatagari" value="0">
			</td></tr>
		</table>
		<table width="755px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<!--ヘッダー部-->
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="4%" rowspan=2><font color=white>日<br>付</font></td>
			<td nowrap width="3%" rowspan=2><font color=white>曜<br>日</font></td>
			<td nowrap width="7%" rowspan=2><a href="javascript:afOpenWindow();"><font color=yellow>勤務<br>区分</font></a></td>
			<td nowrap width="7%" rowspan=2><font color=white>出勤</font></td>
			<td nowrap width="7%" rowspan=2><font color=white>退勤</font></td>
			<td nowrap width="14%" colspan=2><font color=white>休憩①</font></td>
			<td nowrap width="14%" colspan=2><font color=white>休憩②</font></td>
			<td nowrap width="14%" colspan=2><font color=white>休憩③</font></td>
			<td nowrap width="24%" colspan=4><font color=white>単価時間</font></td>
			<td nowrap width="6%" rowspan=2><font color=white>実労<br>時間</font></td></tr>
		<tr height="13" align="center" bgcolor=<% = WORK_TABLE_TITLE %>>
			<td nowrap width="7%"><font color=white>開始</font></td>
			<td nowrap width="7%"><font color=white>終了</font></td>
			<td nowrap width="7%"><font color=white>開始</font></td>
			<td nowrap width="7%"><font color=white>終了</font></td>
			<td nowrap width="7%"><font color=white>開始</font></td>
			<td nowrap width="7%"><font color=white>終了</font></td>
			<td nowrap width="6%"><font color=white>①</font></td>
			<td nowrap width="6%"><font color=white>②</font></td>
			<td nowrap width="6%"><font color=white>③</font></td>
			<td nowrap width="6%"><font color=white>④</font></td></tr>
		</table></div></td></tr>
<%	
	call asCommonHTML
end sub
%>

<%
Sub asCommonHTML()
'************************************************************************
'*  関数名　　: asCommonHTML 
'*  版数　　　: 001
'*  機能概要　: 共通HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintIdx2			'ﾙｰﾌﾟｶｳﾝﾀ2
Dim apintWidth			'ﾃｰﾌﾞﾙｾﾙ幅
Dim apintWidth2			'ﾃｰﾌﾞﾙｾﾙ幅2
Dim apstrTextValue(7)	'ﾃｰﾌﾞﾙﾃﾞｰﾀ
Dim apstrTextPty		'ﾃｰﾌﾞﾙﾌﾟﾛﾊﾟﾃｨ

Const KIRIAGE = 0
Const KIRISUTE = 1

%>
	<tr><td>
		<div id="Layer_Bottom" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; top: 75px;">
		<table width="755px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
			 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
		<form name="frmUpdate" method="post" action="update.asp" target="_self">
		<!--明細部-->
<%	'データの数分ﾙｰﾌﾟ
	for apintIdx=0 to agintCnt-1
		if cint(agstrInf(22,apintIdx))=1 then
		%>
		<tr align="left" nowrap bgcolor=Khaki height="25px"><%
		else%>
		<tr align="left" nowrap bgcolor=<% = WORK_TABLE_FIELD %> height="25px"><%
		end if
%>
<%		if agblnSelect=0 then
		'日別入力の場合	
			if (cint(agstrInf(23,apintIdx)) = 0 AND agstrDate <= agstrLastShime) OR _
			   (cint(agstrInf(23,apintIdx)) <> 0 AND agstrDate <= agstrLastShimePA) Then
'				for apintIdx2=0 to 7
'					apstrTextValue(apintIdx2) = agstrInf(4-agblnSelect+apintIdx2,apintIdx)
'				next
				apstrTextPty = "hidden"
			else
'				for apintIdx2=0 to 7
'					apstrTextValue(apintIdx2) = ""
'				next

				apstrTextPty = "text"

'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi Begin
				'修正区分
				'店舗起動時、修正区分が(1:店舗修正不可）の時、社員は出力しない
				if cstr(Session("WK_ComType"))= con_tenpo then
					select case agintSyuseiKbn  
					case "1" 
						if cint(agstrInf(23,apintIdx)) = 0 then
							apstrTextPty = "hidden"
						end if
					case "2"
						apstrTextPty = "hidden"
					end select
				end if
			
'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi End
				
			end if
			
			select case apstrTextPty
			case "hidden"
				for apintIdx2=0 to 7
					apstrTextValue(apintIdx2) = agstrInf(4-agblnSelect+apintIdx2,apintIdx)
				next
			case "text"
				for apintIdx2=0 to 7
					apstrTextValue(apintIdx2) = ""
				next
			end select
			
			apintWidth = "6%"
			apintWidth2 = "5%"%>	
			<td nowrap align="right" width="8%"><%=agstrInf(0,apintIdx)%>
				<input type="hidden" name="hidSyainCd" value="<%=agstrInf(0,apintIdx)%>">
				<input type="hidden" name="hidWorkDate" value="<%=agstrDate%>"></td>
			<td width="11%"><%=agstrInf(1,apintIdx)%></td>
			<td nowrap align="center" width="2%"><%=agstrInf(2,apintIdx)%></td>
			<td nowrap width="6%">
				<input type="<%=apstrTextPty%>" name="txtKinmKbn" style="width:14px; text-align:right" onblur="afKinmuKbn(this.value,<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;" 
					   value="<%=agstrInf(3,apintIdx)%>" maxlength="1" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"><font id="idKbn"><%=agstrKinmKbn(cint(agstrInf(3,apintIdx)))%></font>
				<input type="hidden" name="hidKinmKbn" value="<%=agstrInf(3,apintIdx)%>">
				<input type="hidden" name="hidOuenFlg" value="<%=agstrInf(22,apintIdx)%>"></td>
<%		else
		'社員別入力の場合	
			if (cint(agstrInf(23,apintIdx)) = 0 AND agstrInf(21,apintIdx) <= agstrLastShime) OR _
			   (cint(agstrInf(23,apintIdx)) <> 0 AND agstrInf(21,apintIdx) <= agstrLastShimePA) Then
'				for apintIdx2=0 to 7
'					apstrTextValue(apintIdx2) = agstrInf(4-agblnSelect+apintIdx2,apintIdx)
'				next
				apstrTextPty = "hidden"
			else
'				for apintIdx2=0 to 7
'					apstrTextValue(apintIdx2) = ""
'				next
				apstrTextPty = "text"
'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi Begin
				'修正区分
				'店舗起動時、修正区分が(1:店舗修正不可）の時、社員は出力しない
				if cstr(Session("WK_ComType"))= con_tenpo then
					select case agintSyuseiKbn  
					case "1" 
						if cint(agstrInf(23,apintIdx)) = 0 then
							apstrTextPty = "hidden"
						end if
					case "2"
						apstrTextPty = "hidden"
					end select
				end if

'Rev 1.3.2 2002/03/26(Tue) By J.Yamaguchi End			
			end if			
			
			select case apstrTextPty
			case "hidden"
				for apintIdx2=0 to 7
					apstrTextValue(apintIdx2) = agstrInf(4-agblnSelect+apintIdx2,apintIdx)
				next
			case "text"
				for apintIdx2=0 to 7
					apstrTextValue(apintIdx2) = ""
				next
			end select
			
			apintWidth = "7%"	
			apintWidth2 = "6%"	%>
			<td nowrap align="right" width="4%"><%=agstrInf(0,apintIdx)%>
				<input type="hidden" name="hidSyainCd" value="<%=aglngSyainCd%>">
				<input type="hidden" name="hidWorkDate" value="<%=agstrInf(21,apintIdx)%>"></td>
			<td nowrap align="center" width="3%"><%=agstrInf(1,apintIdx)%></td>
			<td nowrap width="7%">
				<input type="<%=apstrTextPty%>" name="txtKinmKbn" style="width:14px; text-align:right" onblur="afKinmuKbn(this.value,<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;" 
					   value="<%=agstrInf(2,apintIdx)%>" maxlength="1" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}">
				<font id="idKbn"><%=agstrKinmKbn(cint(agstrInf(2,apintIdx)))%></font>
				<input type="hidden" name="hidKinmKbn" value="<%=agstrInf(2,apintIdx)%>">
				<input type="hidden" name="hidOuenFlg" value="<%=agstrInf(22,apintIdx)%>"></td>
<%		end if	
%>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(0)%>
<!--				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(4-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtSyukkin" style="width:100%" value="<%=agstrInf(4-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRIAGE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidSyainKbn" value="<%=agstrInf(23,apintIdx)%>">
				<input type="hidden" name="hidSyukkin" value="<%=agstrInf(4-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidWork" value="<%=agstrInf(16-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidTan1" value="<%=agstrInf(12-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidTan2" value="<%=agstrInf(13-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidTan4" value="<%=agstrInf(15-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidTan3" value="<%=agstrInf(14-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidRest1" value="<%=agstrInf(17-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidRest2" value="<%=agstrInf(18-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidRest3" value="<%=agstrInf(19-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidTenpoCd" value="<%=agstrInf(20-agblnSelect,apintIdx)%>">
				<input type="hidden" name="hidBusyoCd" value="<%=agstrInf(21-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(1)%>
<!--				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(5-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtTaikin" style="width:100%" value="<%=agstrInf(5-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndSyukkin%>,<%=KIRISUTE%>)){afKbnSet(<%=apintIdx%>);frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidTaikin" value="<%=agstrInf(5-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(2)%>
<!--				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(6-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtRest1S" style="width:100%" value="<%=agstrInf(6-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest1S" value="<%=agstrInf(6-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(3)%>
<!--				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(7-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtRest1E" style="width:100%" value="<%=agstrInf(7-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest1E" value="<%=agstrInf(7-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(4)%>
<!--				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(8-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtRest2S" style="width:100%" value="<%=agstrInf(8-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest2S" value="<%=agstrInf(8-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(5)%>
<!--				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(9-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtRest2E" style="width:100%" value="<%=agstrInf(9-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest2E" value="<%=agstrInf(9-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(6)%>
<!--
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(10-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtRest3S" style="width:100%" value="<%=agstrInf(10-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRISUTE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest3S" value="<%=agstrInf(10-agblnSelect,apintIdx)%>"></td>
			<td nowrap width="<%=apintWidth%>" align="center"><%=apstrTextValue(7)%>
<!--
				<% if apstrTextPty = "hidden" then%>
				<%= agstrInf(11-agblnSelect,apintIdx)%>
				<% end if %>
-->
				<input type="<%=apstrTextPty%>" name="txtRest3E" style="width:100%" value="<%=agstrInf(11-agblnSelect,apintIdx)%>" maxlength="5" onfocus="this.focus();if(frmCommand.hidLine.value!=<%=apintIdx%>){afSaikeisan(frmCommand.hidLine.value);}"
				onblur="if(afTimeRound(this,<%=agstrRndRest%>,<%=KIRIAGE%>)){frmCommand.hidLine.value=<%=apintIdx%>;}">
				<input type="hidden" name="hidRest3E" value="<%=agstrInf(11-agblnSelect,apintIdx)%>"></td>
	<%	if agstrInf(12-agblnSelect,apintIdx)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka1">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka1"><%=FormatNumber(agstrInf(12-agblnSelect,apintIdx),2,-1,0,-1)%></td>
	<%	end if	
		if agstrInf(13-agblnSelect,apintIdx)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka2">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka2"><%=FormatNumber(agstrInf(13-agblnSelect,apintIdx),2,-1,0,-1)%></td>
	<%	end if	
		if agstrInf(14-agblnSelect,apintIdx)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka3">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka3"><%=FormatNumber(agstrInf(14-agblnSelect,apintIdx),2,-1,0,-1)%></td>
	<%	end if	
		if agstrInf(15-agblnSelect,apintIdx)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka4">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idTanka4"><%=FormatNumber(agstrInf(15-agblnSelect,apintIdx),2,-1,0,-1)%></td>
	<%	end if	
		if agstrInf(16-agblnSelect,apintIdx)=0 then		
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idJitudo">&nbsp;</td>
	<%	else
	%>			<td nowrap align="right" width="<%=apintWidth2%>" id="idJitudo"><%=FormatNumber(agstrInf(16-agblnSelect,apintIdx),2,-1,0,-1)%></td>
	<%	end if	
	%>		</tr>
	
<%	next	%>
			<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
			<input type="hidden" name="hidKirikaeTime" value="<%=agstrChgTime%>">
			<input type="hidden" name="hidMatagari" value="0">
		</form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidLine">
			<input type="hidden" name="hidCommandPhase" value="1"></form>
		</table></div></td></tr>
	</table></center>
<% call asEditJAVA %>
</body>

</html>

<%
end sub
%>

<%
Sub asSetKinmuKbn()
'************************************************************************
'*  関数名　　: asSetKinmuKbn 
'*  版数　　　: 001
'*  機能概要　: 勤務区分ｾｯﾄ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 山村
'************************************************************************
    '勤務区分ｾｯﾄ
    agstrKinmKbn(0)="通常"
    agstrKinmKbn(1)="休出"
    agstrKinmKbn(2)="公休"
    agstrKinmKbn(3)="有給"
    agstrKinmKbn(4)="代休"
    agstrKinmKbn(5)="欠勤"
    agstrKinmKbn(6)="忌引"
end sub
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
'*  更新履歴　: 2001/08/07 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
'	case 1
'		apstrMsg = "該当する社員がいません"
	case 2
		apstrMsg = "勤怠基本マスタが設定されていないか<br>該当する社員が存在しません"
	case 1,3
		apstrMsg = "該当するデータがありません"
	case 4
		apstrMsg = "対象となる社員がいません"
	case 99
		apstrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="frmCommand.submit();afSendSyainNm();" onunload="asWindowChk();">
	<table width=100% height=100%>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>

<script Language="JavaScript">
<!--
function afSendSyainNm()
{
	parent.fraSearch.idSyainNm.innerText = " " + "<%=agstrSyainNm%>";
}
//-->
</script>

</html>
<%
	
end sub
%>




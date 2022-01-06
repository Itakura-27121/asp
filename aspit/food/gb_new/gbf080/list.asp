<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/03 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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

    //検索ボタン使用不可解除
    function CommandRedrawOK() {
        parent.fraCommand.imgSearchimg.removeAttribute("disabled");
        parent.fraCommand.imgSearchimg.src = "../images/kensakukaishi.gif";
    }
	
function chkCheck()
{
	if ((frmShime.chkSyain.checked==true) || (frmShime.chkPA.checked==true)){
	    frmShime.btnShime.removeAttribute("disabled");}
	else{
	    frmShime.btnShime.setAttribute("disabled", true);}
	if (frmShime.chkSyain.checked==true){
		frmShime.chkSyain.value=1}
	else{
		frmShime.chkSyain.value=0}
	if (frmShime.chkPA.checked==true){
		frmShime.chkPA.value=1}
	else{
		frmShime.chkPA.value=0}
}
//-->
</script>
</head>

<%
'□□□□□□□□□□□　変数宣言　□□□□□□□□□□□
	Dim aglngKigyoCd		'企業CD
	Dim agstrToday			'本日度
	Dim	agstrMonth			'今月度
	Dim	agstrMonthPA		'今月度PA
	Dim agstrChgTime		'日付切替時間
	
	Dim agstrShimeDay		'勤怠締日
	Dim agstrShimeDayPA		'勤怠締日PA
	Dim agintGetudoFlg		'月度ﾌﾗｸﾞ
	Dim agintGetudoFlgPA	'月度ﾌﾗｸﾞPA
	
	Dim agstrLastShime		'締F締年月
	Dim agstrLastShimePA	'締F締年月PA
	Dim agstrLastShime_Fr	'締F締日_From
	Dim agstrLastShimePA_Fr	'締F締日PA_From
	Dim agstrLastShime_To	'締F締日_To
	Dim agstrLastShimePA_To	'締F締日PA_To
	
	Dim agintSyoriFlg
	Dim agintSyoriFlgPA
	Dim agintSyoriResult
	Dim agintSyoriResultPA
	
'∞∞∞∞ FC対応 Start ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	Dim aglngOwnerKigyoCD	'FCｵｰﾅｰ企業CD
	Dim agintShimeJoken		'締単位条件(0:企業 1:直営/FC)
	Dim apShimeTani
	Dim agstrTenpoNm		'店舗	
'∞∞∞∞ FC対応 End ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	
	Dim agintKbn			'社員･PAの締日相違ﾌﾗｸﾞ(0:同じ、1:異なる)			
	
	Dim agstrShimeYotei		'締対象年月

	call Main()
	'データベース接続解除
	call cfCloseDatabase

Sub Main()
Dim apErrS
Dim apErrP

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")			'企業CD
	agstrShimeYotei = Request("hidShimeM")		'締対象月度
'∞∞∞∞ FC対応 Start ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	aglngOwnerKigyoCD= Request("selTenpo")		'FCｵｰﾅｰ企業CD
	agintShimeJoken= Request("hidrdoShime")		'締単位(0:企業 1:直営/FC)
	if agintShimeJoken="" then
		agintShimeJoken=0
	end if
	agstrTenpoNm	=Request("selTenpoNm")		'店舗ﾃﾞｰﾀ
'∞∞∞∞ FC対応 End ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	if cfConnectDatabase = false then
		call csOutputLogTxt(err.number, "cfConnectDatabase(list.asp):" & err.Description , "Error", "gbf080")
		call asDisplayMsg(99)
		exit sub
	end if
	
	'ﾏｽﾀﾃﾞｰﾀ取得
	if not asGetData() then exit sub
	
	if Request("hidPhase")="1" then
		'apShimeTani=agintShimeJoken
	'ﾃﾞｰﾀ更新(締処理)
		if cint(agintKbn)=0 then
			'社員･PAの締が同じ場合
			apErrS = afUpdate(2,agstrShimeYotei,agstrLastShime_Fr,agstrLastShime_To,0)
		else
			'社員･PAの締が異なる場合
			apErrS = 1
			apErrP = 1
			if Request("chkSyain")="1" then
				'社員締
				apErrS = afUpdate(0,agstrShimeYotei,agstrLastShime_Fr,agstrLastShime_To,Request("chkPA"))
			end if
			if Request("chkPA")="1" then
				'PA締
				apErrP = afUpdate(1,agstrShimeYotei,agstrLastShimePA_Fr,agstrLastShimePA_To,0)
			end if
		end if
	else
	'対象データ検索
	end if
	'勤怠締F取得
	if not asGetShimeF() then exit sub

%>	
<script language="javascript">
<!--
    CommandRedrawOK();
//-->
</script>
<%
	call asEditHTML
	
end sub
%>

<%
function asGetShimeF() 
'************************************************************************
'*  関数名　　: Sub asGetShimeF()
'*  版数　　　: 001
'*  機能概要　: 締ファイル取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	asGetShimeF = false	'初期化

	agintSyoriFlg = 0
	agintSyoriFlgPA = 0
	agintSyoriResult = 0
	agintSyoriResultPA = 0
	agstrLastShime = ""
	agstrLastShimePA = ""
	
'∞∞∞∞ FC対応 Start ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
'	apstrSQL = " SELECT 締年月度,締年月度PA,処理中ﾌﾗｸﾞ,処理中ﾌﾗｸﾞPA,結果CD,結果CDPA"
'	apstrSQL = apstrSQL & " FROM B_勤怠締F"
'	apstrSQL = apstrSQL & " WHERE 企業CD= " & aglngKigyoCd
'	if agintShimeJoken="1" then
'		apstrSQL = apstrSQL & " AND (店舗CD IN(SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
'		apstrSQL = apstrSQL & " AND FCｵｰﾅｰ企業CD IN(" & aglngOwnerKigyoCD & ")) OR 店舗CD=0)"
'	else
'		apstrSQL = apstrSQL & " AND 店舗CD=0"
'	end if
	
	if agintShimeJoken=0 then	'企業
		apstrSQL = " SELECT 締年月度,締年月度PA,処理中ﾌﾗｸﾞ,処理中ﾌﾗｸﾞPA,結果CD,結果CDPA"
		apstrSQL = apstrSQL & " FROM B_勤怠締F"
		apstrSQL = apstrSQL & " WHERE 企業CD= " & aglngKigyoCd
		apstrSQL = apstrSQL & " AND 店舗CD=0"
	else
		apstrSQL = " SELECT MIN(締年月度) ,MIN(締年月度PA),"
		apstrSQL = apstrSQL & " WK_最終締.処理中ﾌﾗｸﾞ,WK_最終締.処理中ﾌﾗｸﾞPA,"
		apstrSQL = apstrSQL & " WK_最終締.結果CD,WK_最終締.結果CDPA"
		apstrSQL = apstrSQL & " FROM (SELECT M_店舗.企業CD,M_店舗.店舗CD,"
		apstrSQL = apstrSQL & "              CASE WHEN IsNUll(B_勤怠締F.締年月度,'')>=IsNUll(WK_企業締.締年月度,'')"
		apstrSQL = apstrSQL & "                   THEN IsNUll(B_勤怠締F.締年月度,'')"
		apstrSQL = apstrSQL & "                   ELSE IsNUll(WK_企業締.締年月度,'') END 締年月度,"
		apstrSQL = apstrSQL & "              CASE WHEN IsNUll(B_勤怠締F.締年月度PA,'')>=IsNUll(WK_企業締.締年月度PA,'')"
		apstrSQL = apstrSQL & "                   THEN IsNUll(B_勤怠締F.締年月度PA,'')"
		apstrSQL = apstrSQL & "                   ELSE IsNUll(WK_企業締.締年月度PA,'') END 締年月度PA,"
		apstrSQL = apstrSQL & "              IsNUll(B_勤怠締F.処理中ﾌﾗｸﾞ,0) 処理中ﾌﾗｸﾞ,"
		apstrSQL = apstrSQL & "              IsNUll(B_勤怠締F.処理中ﾌﾗｸﾞPA,0) 処理中ﾌﾗｸﾞPA,"
		apstrSQL = apstrSQL & "              IsNUll(B_勤怠締F.結果CD,0) 結果CD,"
		apstrSQL = apstrSQL & "              IsNUll(B_勤怠締F.結果CDPA,0) 結果CDPA"
		apstrSQL = apstrSQL & "         FROM M_店舗"
		apstrSQL = apstrSQL & "    LEFT JOIN B_勤怠締F"
		apstrSQL = apstrSQL & "           ON M_店舗.企業CD=B_勤怠締F.企業CD"
		apstrSQL = apstrSQL & "          AND  M_店舗.店舗CD=B_勤怠締F.店舗CD"
		apstrSQL = apstrSQL & "    LEFT JOIN (SELECT * FROM B_勤怠締F"
		apstrSQL = apstrSQL & "                WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=0) WK_企業締"
		apstrSQL = apstrSQL & "           ON  M_店舗.企業CD=WK_企業締.企業CD"
		apstrSQL = apstrSQL & " WHERE M_店舗.企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & "   AND FCｵｰﾅｰ企業CD IN(" & aglngOwnerKigyoCD & ")"
		apstrSQL = apstrSQL & " ) WK_最終締"
		apstrSQL = apstrSQL & " GROUP BY WK_最終締.処理中ﾌﾗｸﾞ,WK_最終締.処理中ﾌﾗｸﾞPA,"
		apstrSQL = apstrSQL & " WK_最終締.結果CD,WK_最終締.結果CDPA	"
	End if	
'∞∞∞∞ FC対応 End ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
'Response.Write apstrSQL
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetShimeF(list.asp):" & err.Description , "Error", "gbf080")
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		agstrLastShime = apstrTemp(0,0)		'締日
		agstrLastShimePA = apstrTemp(1,0)	'締日PA	
		agintSyoriFlg = apstrTemp(2,0)
		agintSyoriFlgPA = apstrTemp(3,0) 	
		agintSyoriResult = apstrTemp(4,0)  
		agintSyoriResultPA = apstrTemp(5,0) 
	end select

	'最終締日の取得(勤怠締Fにデータがない場合は、勤怠 Or 応援から締日を判断　最旧データの1月度前を設定)
	if (agstrLastShime="" or isnull(agstrLastShime)) then
		if cint(agintKbn) = 1 then
			call afGetKintaiF(0)
		else
			call afGetKintaiF(2)
		end if
	end if
	if (agstrLastShimePA="" or isnull(agstrLastShimePA)) then
		if cint(agintKbn) = 1 then
			call afGetKintaiF(1)
		else
			call afGetKintaiF(2)
		end if
	end if
	
	asGetShimeF = true	'戻値ｾｯﾄ
			
end function
%>

<%
function afGetKintaiF(apKbn)
'************************************************************************
'*  関数名　　: Sub asGetData()
'*  版数　　　: 001
'*  機能概要　: 勤怠・応援データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp()
Dim apintTemp
Dim apstrSQL 

	select case cint(apKbn)
	case 0
		xStr = " AND M_社員.社員区分 = 0 " 
	case 1
		xStr = " AND M_社員.社員区分 <> 0 "
	case else 
		xStr = ""
	end select 
		
	apstrSQL = "SELECT MIN(年月日) FROM (" & _
			   "SELECT 年月日 FROM B_勤怠F " & _
			   "INNER JOIN M_社員 ON B_勤怠F.企業CD = M_社員.企業CD AND B_勤怠F.社員CD = M_社員.社員CD " & _
			   "WHERE B_勤怠F.企業CD = " & aglngKigyoCd & xStr & _
			   "UNION " & _
			   "SELECT 年月日 FROM B_応援F " & _
			   "INNER JOIN M_社員 ON B_応援F.企業CD = M_社員.企業CD AND B_応援F.社員CD = M_社員.社員CD " & _
			   "WHERE B_応援F.企業CD = " & aglngKigyoCd & xStr & ") as データ" 

	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKintaiF(list.asp):" & err.Description , "Error", "gbf080")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select

	if isnull(apstrTemp(0,0)) then
		apstrTemp(0,0)=agstrMonth
	end if
	
	select case cint(apKbn)
	case 0
		call csGetGetudo(apstrTemp(0,0),agstrShimeDay,agintGetudoFlg,agstrLastShime)			'月度取得
		agstrLastShime = Format(dateadd("m",-1,agstrLastShime),"yyyy/mm")
	case 1
		call csGetGetudo(apstrTemp(0,0),agstrShimeDayPA,agintGetudoFlgPA,agstrLastShimePA)		'月度PA取得
		agstrLastShimePA = Format(dateadd("m",-1,agstrLastShimePA),"yyyy/mm")
	case else 
		call csGetGetudo(apstrTemp(0,0),agstrShimeDay,agintGetudoFlg,agstrLastShime)			'月度取得
		agstrLastShime = Format(dateadd("m",-1,agstrLastShime),"yyyy/mm")
		agstrLastShimePA = agstrLastShime
	end select 
end function
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData()
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
Dim apstrShime
Dim apstrGetudoFlg
	
	asGetData = false	'初期化

	apstrSQL = "SELECT 日付切替時刻,締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description , "Error", "gbf080")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	agstrShimeDay = apstrTemp(1,0)		'締日
	agintGetudoFlg = apstrTemp(2,0)		'月度ﾌﾗｸﾞ
	agstrShimeDayPA = apstrTemp(3,0)	'締日PA
	agintGetudoFlgPA = apstrTemp(4,0)	'月度ﾌﾗｸﾞPA
	
	apstrTempDay = cfSetDatetime		'システム日付
	
	call csGetTodayDate(apstrTempDay,apstrTemp(0,0),agstrToday)						'当日度取得
	call csGetGetudo(agstrToday,agstrShimeDay,agintGetudoFlg,agstrMonth)			'月度取得
	call csGetGetudo(agstrToday,agstrShimeDayPA,agintGetudoFlgPA,agstrMonthPA)		'月度PA取得

	'締対象年月の開始日、終了日取得
    call csGetGetudoDate(agstrShimeYotei,agstrShimeDay,agintGetudoFlg,agstrLastShime_Fr,agstrLastShime_To)			
	'締対象年月の開始日、終了日取得(パート/アルバイト)
    call csGetGetudoDate(agstrShimeYotei,agstrShimeDayPA,agintGetudoFlgPA,agstrLastShimePA_Fr,agstrLastShimePA_To)	

'	if (cint(agstrShimeDay) <> cint(agstrShimeDayPA)) or (cint(agintGetudoFlg) <> cint(agintGetudoFlgPA)) then
		agintKbn=1
'	else
'		agintKbn=0
'	end if
	
	asGetData = true	'戻値ｾｯﾄ
			
end function
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apchkSyain
Dim apchkPA
Dim apbtnButton
Dim apstrSyainMsg
Dim apstrPAMsg
Dim apstrSyainColor
Dim apstrPAColor
Dim apstrSyainColorBk
Dim apstrPAColorBk
Dim apstrCheck
Dim apstrCheckPA
Dim apstrMeta
Dim apstrMsg

	apstrMsg="　"
	apstrSyainMsg="「" & left(agstrShimeYotei,4) & "年" & right(agstrShimeYotei,2) & "月度」の締処理を行います"
	apstrSyainColor="black"
	apstrSyainColorBk=WORK_TABLE_FIELD
	apstrCheck="checked"

	
'メッセージ変更(勤怠F→勤怠情報・応援F→応援情報)　Rev2.1.0 by hayashida 2001/11/21 ----S	

	'社員データチェック
	if cint(agintSyoriFlg)=1 then
		apchkSyain = "disabled"
		apstrSyainMsg = "<b><marquee>" & left(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),2)  & _
						"月度分　締処理中 ～ しばらくおまちください</marquee></b>"
		apstrSyainColor="red"
		apstrSyainColorBk="LightSeaGreen"
		apstrCheck="checked"
		apstrMeta ="<META HTTP-EQUIV=Refresh CONTENT=10;URL=list.asp?hidShimeM=" & agstrShimeYotei & "&hidrdoShime=" & agintShimeJoken & "&selTenpoNm=" & agstrTenpoNm & "&selTenpo=" & aglngOwnerKigyoCD & "&hidPhase=0>"
		apstrMsg="１０秒おきに自動的に更新されます。"
		apbtnButton="disabled"
	else
		select case cint(agintSyoriResult)
		case 10
			apstrSyainColorBk=WORK_TABLE_FIELD
			apstrSyainColor="red"
			apstrSyainMsg = left(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),2)  & _
							"月度の締処理で勤怠情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
		case 20
			apstrSyainColorBk=WORK_TABLE_FIELD
			apstrSyainColor="red"
			apstrSyainMsg = left(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),2)  & _
							"月度の締処理で応援情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
		
		case 30
			apstrSyainColorBk=WORK_TABLE_FIELD
			apstrSyainColor="red"
			apstrSyainMsg = left(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),2)  & _
							"月度の締処理で勤怠エラー情報に<br>未確認データがありました<br>締処理はキャンセルされました</marquee>"

		end select	 
		if agstrToday <= agstrLastShime_To then
			'締対象が当月分の場合
			apchkSyain = "disabled"
			apstrSyainMsg = "当月分以降の締めを行うことはできません"
			apstrSyainColor="red"
			apstrCheck=""
			apbtnButton="disabled"
		else

			if agstrShimeYotei <= agstrLastShime then
				'締対象がすでに締済みの場合
				apchkSyain = "disabled"
				apstrSyainMsg = "締済み"
				apstrSyainColor="white"
				apstrSyainColorBk="gray"
				apstrCheck=""
				apbtnButton="disabled"
			else
				if agstrShimeYotei > Format(dateadd("m",1,agstrLastShime),"yyyy/mm") then
					'締対象月の前月度以前のデータが締められていない場合
					apchkSyain = "disabled"
					apstrSyainMsg = "「" & left(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShime),"yyyy/mm"),2)  & "月度」を先に勤怠締を行ってください"
					apstrSyainColor="red"
					apstrCheck=""
					apbtnButton="disabled"
				else
				
				end if
			end if	
		end if		
	end if
	'P/Aデータチェック
	apstrPAMsg="「" & left(agstrShimeYotei,4) & "年" & right(agstrShimeYotei,2) & "月度」の締処理を行います"
	apstrPAColor="black"
	apstrPAColorBk=WORK_TABLE_FIELD
	apstrCheckPA="checked"
	if cint(agintSyoriFlgPA)=1 then
		apchkPA = "disabled"
		apstrPAMsg = "<b><marquee>" & left(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),2)  & _
					 "月度分　締処理中 ～ しばらくおまちください</marquee></b>"
		apstrPAColor="red"
		apstrPAColorBk="LightSeaGreen"
		apstrCheckPA="checked"
		apstrMeta ="<META HTTP-EQUIV=Refresh CONTENT=10;URL=list.asp?hidShimeM=" & agstrShimeYotei & "&hidrdoShime=" & agintShimeJoken & "&selTenpoNm=" & agstrTenpoNm & "&hidPhase=0&selTenpo=" & aglngOwnerKigyoCD & ">"
		apstrMsg="１０秒おきに自動的に更新されます。"
		apbtnButton="disabled"
	else
		select case cint(agintSyoriResultPA)
		case 10
			apstrPAColorBk=WORK_TABLE_FIELD
			apstrPAColor="red"
			apstrPAMsg =  left(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),2)  & _
						 "月度の締処理で勤怠情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
		case 20
			apstrPAColorBk=WORK_TABLE_FIELD
			apstrPAColor="red"
			apstrPAMsg =  left(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),2)  & _
						 "月度の締処理で応援情報にエラーがありました<br>締処理はキャンセルされました</marquee>"
		
		case 30
			apstrSyainColorBk=WORK_TABLE_FIELD
			apstrSyainColor="red"
			apstrSyainMsg = left(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),2)  & _
							"月度の締処理で勤怠エラー情報に<br>未確認データがありました<br>締処理はキャンセルされました</marquee>"
		
		end select	 
		if cint(agintKbn) = 1 then
		'社員、PAの締日が異なる場合
			if agstrToday <= agstrLastShimePA_To then
				'締対象が当月分以降の場合
				apchkPA = "disabled"
				apstrPAMsg = "当月分以降の締めを行うことはできません"
				apstrPAColor="red"
				apstrCheckPA=""
			else
				if agstrShimeYotei <= agstrLastShimePA then
					'締対象月がすでに締められている場合
					apchkPA = "disabled"
					apstrPAMsg = "締済み"
					apstrPAColor="white"
					apstrPAColorBk="gray"
					apstrCheckPA=""
				else
					if agstrShimeYotei > Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm") then
						'締対象月の前月度以前のデータが締められていない場合
						apchkPA = "disabled"
						apstrPAMsg = "「" & left(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),4) & "年" & right(Format(dateadd("m",1,agstrLastShimePA),"yyyy/mm"),2)  & "月度」を先に勤怠締を行ってください"
						apstrPAColor="red"
						apstrCheckPA=""
					else
						apbtnButton=""
					end if
				end if
			end if
		end if
	end if
	
	
'メッセージ変更(勤怠F→勤怠情報・応援F→応援情報)　Rev2.1.0 by hayashida 2001/11/21 ----E	

	
			
%>

<body>
	<%=apstrMeta%>
	<table width="100%" height="100%">
	<tr valign="middle"><td>
		<center>
		<form name="frmShime" action="list.asp" target="_self" method="post">
		<font color="blue"><%=apstrMsg%></font>
		<table width="600px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
<%if agintShimeJoken=1 then%>
		<tr height="20px">
			<td nowrap width="100px" bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">企業(E)</font></td>
			<td nowrap width="120px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="4"><%=agstrTenpoNm%></td>
		</tr>
<%end if%>
<%
	if cint(agintKbn) = 0 then
%>
		<tr height="40px">
			<td nowrap width="120px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<%=left(agstrLastShime_Fr,4)%>年<%=mid(agstrLastShime_Fr,6,2)%>月<%=right(agstrLastShime_Fr,2)%>日～<br>
				<%=left(agstrLastShime_To,4)%>年<%=mid(agstrLastShime_To,6,2)%>月<%=right(agstrLastShime_To,2)%>日</td>
			<td nowrap width="430px" bgcolor="<% = apstrSyainColorBk %>">
				<font color="<%=apstrSyainColor%>"><%=apstrSyainMsg%></font></td>
			<td nowrap width="50px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="submit" name="btnShime" value="締実行" <%=apchkSyain%>></td></tr>
<%	else	%>
		<tr height="40px">
			<td nowrap width="100px" bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">社員</font></td>
			<td nowrap width="120px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<%=left(agstrLastShime_Fr,4)%>年<%=mid(agstrLastShime_Fr,6,2)%>月<%=right(agstrLastShime_Fr,2)%>日～<br>
				<%=left(agstrLastShime_To,4)%>年<%=mid(agstrLastShime_To,6,2)%>月<%=right(agstrLastShime_To,2)%>日</td>
			<td nowrap width="350px" bgcolor="<% = apstrSyainColorBk %>">
				<font color="<%=apstrSyainColor%>"><%=apstrSyainMsg%></font></td>
			<td nowrap width="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkSyain" value="1" <%=apchkSyain%> onclick="chkCheck();" <%=apstrCheck%>></td>
			<td nowrap width="50px" bgcolor="<% = WORK_TABLE_FIELD %>" rowspan="2">
				<input type="submit" name="btnShime" value="締実行" <%=apbtnButton%>></td></tr>
		<tr height="40px">
			<td nowrap width="100px" bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">パート・アルバイト</font></td>
			<td nowrap width="120px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<%=left(agstrLastShimePA_Fr,4)%>年<%=mid(agstrLastShimePA_Fr,6,2)%>月<%=right(agstrLastShimePA_Fr,2)%>日～<br>
				<%=left(agstrLastShimePA_To,4)%>年<%=mid(agstrLastShimePA_To,6,2)%>月<%=right(agstrLastShimePA_To,2)%>日</td>
			<td nowrap width="350px" bgcolor="<% = apstrPAColorBk %>">
				<font color="<%=apstrPAColor%>"><%=apstrPAMsg%></font></td>
			<td nowrap width="20px" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="checkbox" name="chkPA" value="1" <%=apchkPA%> onclick="chkCheck();" <%=apstrCheckPA%>></td></tr>
<%
	end if
%>
			<input type="hidden" name="hidPhase" value="1">
			<input type="hidden" name="hidShimeM" value="<%=agstrShimeYotei%>">
			<input type="hidden" name="hidrdoShime" value="<%=agintShimeJoken%>">
			<input type="hidden" name="selTenpo" value="<%=aglngOwnerKigyoCD%>">
			<input type="hidden" name="selTenpoNm" value="<%=agstrTenpoNm%>">		
		</table>
		</form></td></tr>
	</table>
<%	

end sub
%>

<%
function afUpdate(apKbn,apstrGetudo,apstrFDay,apstrEDay,apFlg)
'************************************************************************
'*  関数名　　: afUpdate 
'*  版数　　　: 001
'*  機能概要　: 締処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintError
Dim apintErrorPA
Dim apobjCommand	'ｺﾏﾝﾄﾞ
Dim apstrTemp()
Dim apintTemp
Dim wshShell		'オブジェクト
Dim apstrCommand	
Dim agstrSakuseiYMD
Dim apstrFCKigyo
Dim agstrSessionID
Dim xStrComm
Dim apStrComm
Dim xIntCnt

	on error resume next

	'データベース接続
'	if not(cfConnectDatabase) then 
'		call asDisplayMsg(99)	'接続エラー
'		exit function
'	end if
	
	agstrSakuseiYMD=cfSetDatetime	
	
'∞∞∞∞ FC対応 Start ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	if agintShimeJoken=0 then	'企業
		xStr = "SELECT 企業CD FROM B_勤怠締F WHERE 企業CD= " & aglngKigyoCd & " AND 店舗CD=0"
		select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,false)
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afUpdate(list.asp):" & err.Description , "Error", "gbf080")
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
	'		xStr = "INSERT INTO B_勤怠締F (企業CD,締年月度,締年月度PA,処理中ﾌﾗｸﾞ,処理中ﾌﾗｸﾞPA,結果CD,結果CDPA,ﾕｰｻﾞID,更新日付) " & _
	'			   "VALUES (" & aglngKigyoCd & ",'','',(CASE WHEN " & apKbn & " = 1 THEN 0 ELSE 1 END)," & _
	'			   "(CASE WHEN " & apKbn & " = 0 THEN 0 ELSE 1 END),0,0,'" & Session("LogonID") & "','" & cfSetDatetime & "')"
			xStr = " INSERT INTO B_勤怠締F ("
			xStr = xStr & " 企業CD,店舗CD,"
			xStr = xStr & " 締年月度,締年月度PA,"
			xStr = xStr & " 処理中ﾌﾗｸﾞ,処理中ﾌﾗｸﾞPA,"
			xStr = xStr & " 結果CD,結果CDPA,ﾕｰｻﾞID,更新日付)"
			xStr = xStr & " VALUES ("
			xStr = xStr & aglngKigyoCd & ",0,"
			xStr = xStr & " '','',"
			xStr = xStr & " (CASE WHEN " & apKbn & " = 1 THEN 0 ELSE 1 END),"
			xStr = xStr & " (CASE WHEN " & apKbn & " = 0 THEN 0 ELSE 1 END),"
			xStr = xStr & " 0,0,'" & Session("LogonID") & "','" & cfSetDatetime & "')"
		case SQL_SUCCESS
			xStr = "UPDATE B_勤怠締F SET " & _
				   "処理中ﾌﾗｸﾞ = (CASE WHEN " & apKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 1 END)," & _
				   "処理中ﾌﾗｸﾞPA = (CASE WHEN " & apKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 1 END)," & _
				   "ﾕｰｻﾞID = '" & Session("LogonID") & "'," & _
				   "更新日付 ='" & cfSetDatetime & "' " & _
				   "WHERE 企業CD = " & aglngKigyoCd
		end select
	else	'直営/FC
		xStr = " INSERT INTO B_勤怠締F ("
		xStr = xStr & " 企業CD,店舗CD)"
		xStr = xStr & " SELECT M_店舗.企業CD,M_店舗.店舗CD FROM M_店舗"
		xStr = xStr & " LEFT JOIN (SELECT * FROM B_勤怠締F WHERE 企業CD=" & aglngKigyoCd & ") B_勤怠締"
		xStr = xStr & " ON M_店舗.企業CD=B_勤怠締.企業CD AND M_店舗.店舗CD=B_勤怠締.店舗CD"
		xStr = xStr & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND FCｵｰﾅｰ企業CD IN(" & aglngOwnerKigyoCD & ")"
		xStr = xStr & " AND B_勤怠締.企業CD is null"

		objConn.EXECUTE xStr
		
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdate(list.asp):" & err.Description , "Error", "gbf080")
			call asDisplayMsg(99)
			exit function
		end if
		
		xStr = "UPDATE B_勤怠締F SET " & _
			   "処理中ﾌﾗｸﾞ = (CASE WHEN " & apKbn & " = 1 THEN 処理中ﾌﾗｸﾞ ELSE 1 END)," & _
			   "処理中ﾌﾗｸﾞPA = (CASE WHEN " & apKbn & " = 0 THEN 処理中ﾌﾗｸﾞPA ELSE 1 END)," & _
			   "ﾕｰｻﾞID = '" & Session("LogonID") & "'," & _
			   "更新日付 ='" & cfSetDatetime & "' " & _
			   "WHERE 企業CD = " & aglngKigyoCd & _
			   "AND 店舗CD IN(Select 店舗CD From M_店舗 WHERE 企業CD="& aglngKigyoCd & _
			   "               AND FCｵｰﾅｰ企業CD IN(" & aglngOwnerKigyoCD & "))"
	end if
	
	objConn.EXECUTE xStr

	if err<>0 then
		call csOutputLogTxt(err.number, "afUpdate(list.asp):" & err.Description , "Error", "gbf080")
		call asDisplayMsg(99)
		exit function
	end if
	if apFlg="" then apFlg=0
	apstrCommand = cstr(apFlg)
	apstrCommand = apstrCommand & RIGHT("00000000" & cstr(aglngKigyoCd),8)  
	apstrCommand = apstrCommand & cstr(apKbn)
	apstrCommand = apstrCommand & cstr(apstrGetudo)
	apstrCommand = apstrCommand & cstr(apstrFDay)
	apstrCommand = apstrCommand & cstr(apstrEDay)
	apstrCommand = apstrCommand & RIGHT("        " & cstr(Session("LogonID")),8)
	apstrCommand = apstrCommand & ASPIT_TYPE
	apstrCommand = apstrCommand & cstr(agstrSakuseiYMD)
	apstrCommand = apstrCommand & LEFT(cstr(apKbn) & cstr(Session.SessionID) & "                     ",21)
	if agintShimeJoken=1 then	'直営/FC
		For xIntCnt=1 to len(aglngOwnerKigyoCD)+1
			if Mid(aglngOwnerKigyoCD,xIntCnt,1)="," or xIntCnt=len(aglngOwnerKigyoCD)+1 then
				apStrComm=apStrComm & RIGHT("00000000" & cstr(xStrComm),8) 
				if Mid(aglngOwnerKigyoCD,xIntCnt+2,1)<>"" then
					apStrComm=apStrComm & ","
					xStrComm=""
				end if
			else
				if Mid(aglngOwnerKigyoCD,xIntCnt,1)<>" " then
					xStrComm=xStrComm & Trim(Mid(aglngOwnerKigyoCD,xIntCnt,1))
				end if	
			End if
		Next
	Else
		apStrComm=""	
	end if
'∞∞∞∞ FC対応 End ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
'	Response.Write apstrCommand & apStrComm
	'勤怠締EXE実行
	Set wshShell = Server.CreateObject("WScript.Shell")
	'起動元判断フラグ追加 2002/01/07 miyagi
	wshShell.Run SERVER_EXEPATH & "gbf080.exe " & apstrCommand & apStrComm

	Set wshShell=Nothing

end function
%> 

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2001/10/05 Ver 001 版数を001とする  by 山村
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "勤怠基本マスタが設定されていないません"
	case 2
		apstrMsg = "締対象のデータが存在しません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>	
<script language="javascript">
<!--
    CommandRedrawOK();
//-->
</script>
<body>
	<table width="100%" height="100%">
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>

</html>
<%
	
end sub
%>


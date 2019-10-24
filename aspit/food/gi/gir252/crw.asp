<%@ Language=VBScript %>
<% option explicit%>
<%

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 002
'*  機能概要　　　:プレビュー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*  更新履歴　　　: 2010/04/16 Rev 10.4.16 閉店店舗対応、帳票SVF化  by 田中
'*                : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">

<script language="javascript">
<!--  
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%

Dim agintError
Dim agstrSQL
Dim aglngKigyoCD
Dim agintKokyakuCD
Dim agintHoujinKojin
Dim agintBirthFY
Dim agintBirthFM
Dim agintBirthFD
Dim agstrBirthFrom
Dim agintBirthTY
Dim agintBirthTM
Dim agintBirthTD
Dim agstrBirthTo
Dim agintSeibetu
Dim agintSetai
Dim agintKinenFY
Dim agintKinenFM
Dim agintKinenFD
Dim agstrKinenFrom
Dim agintKinenTY
Dim agintKinenTM
Dim agintKinenTD
Dim agstrKinenTo
Dim agintTanjyoM
Dim agintKokyakukbn
Dim agintTantosyaCD
Dim agstrJyusyo
Dim agintTenpoCD
Dim agintSaishinY
Dim agintSaishinM
Dim agintSaishinD
Dim agstrSaishin
Dim aglngKaisu
Dim aglngKingaku
Dim aglngNinzu
Dim agintR
Dim agintF
Dim agintM
Dim agintRFM
Dim agTemp
Dim agarrtemp()
Dim agstrSyuturyokuKensu
Dim agintSort
Dim agintASort
Dim agintRaiten
Dim agintKokyakuTenpo

'20071031弥富Add_start
Dim apintUnit
Dim apstrSessionID
Dim apstrNowTime
Dim apintChgPage
Dim apChgKey
Dim apstrKigyoName
Dim apstrKyakusoCD
Dim apstrAreaCD
Dim apstrTiikiCD
Dim apstrSetteiCD

Dim apHyoujiMsg
Dim apstrSyuturyokujun
Dim apstrSyouKou
dim apstrPrcId
dim apTaisyoKigyo
dim apintDataFlg 
dim apstrWhere
'20071031弥富Add_end
Dim agstrTenpoCd
Dim agstrKigyoKbn

call asMain

sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*          　: Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

dim xIdx 
    
    'プレビュー押下時
    If request("hidSakuseiNitiji") = "" Then
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("顧客台帳")
    End If

	'セッションチェック
	if not cfSessionChk then exit sub

	call csSetPGSTATUS_H()
	apcntStatus = 20
	
	apstrNowTime = cfSetDatetime

	'データベース接続
	if not cfConnectDatabase then
		exit sub
	end if

'プレビュー押下時
if request("hidSakuseiNitiji") = "" then
	' 操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, apstrNowTime)
	end If

	SESSION("PROCID") = "gir252"

	aglngKigyoCD = Session("wk_ComCD") 
	agstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	agstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	agintKokyakuCD = request("txtKokyakuCD")
	agintHoujinKojin = request("selHoujinKojin")
	
	if request("selFromNengo") <> "" then
		agintBirthFY = request("hidBirthYearFrom")
		agintBirthFM = request("selBirthMonthFrom")
		agintBirthFD = request("selBirthDayFrom")
		agstrBirthFrom = cstr(right("0000" & agintBirthFY,4)) & "/" & cstr(right("00" & agintBirthFM,2)) & "/" & cstr(right("00" & agintBirthFD,2))
	end if
	if request("selToNengo") <> "" then
		agintBirthTY = request("hidBirthYearTo")
		agintBirthTM = request("selBirthMonthTo")
		agintBirthTD = request("selBirthDayTo")
		agstrBirthTo = cstr(right("0000" & agintBirthTY,4)) & "/" & cstr(right("00" & agintBirthTM,2)) & "/" & cstr(right("00" & agintBirthTD,2))
	end if
	agintSeibetu = request("selSeibetu")
	agintSetai = request("selSetai")
	
	agintKinenFM = request("selKinenMonthFrom")
	agintKinenFD = request("selKinenDayFrom")
	agstrKinenFrom = cstr(right("00" & agintKinenFM,2)) & "/" & cstr(right("00" & agintKinenFD,2))
	
	agintKinenTM = request("selKinenMonthTo")
	agintKinenTD = request("selKinenDayTo")
	agstrKinenTo = cstr(right("00" & agintKinenTM,2)) & "/" & cstr(right("00" & agintKinenTD,2))
	agintTanjyoM = request("selTanjyoMonth")
	agintTantosyaCD = request("txtTantosyaCD")
	agstrJyusyo = request("txtJyusyo")
	agintTenpoCD = request("selTenpo")
	agintSaishinY = request("selSaishinYear")
	agintSaishinM = request("selSaishinMonth")
	agintSaishinD = request("selSaishinDay")
	agstrSaishin = cstr(right("0000" & agintSaishinY,4)) & "/" & cstr(right("00" & agintSaishinM,2)) & "/" & cstr(right("00" & agintSaishinD,2))
	aglngKaisu = request("txtKaisu")
	aglngKingaku = request("txtKingaku")
	aglngNinzu = request("txtNinzu")
	agintR = request("selRrank")
	agintF = request("selFrank")
	agintM = request("selMrank")
	agintRFm = request("selRFMrank")
	
	agintSort = request("rdoSort")
	agintASort = request("rdoAsort")
	agintRaiten = request("selDaisyo")
	agintKokyakuTenpo = request("selKokyakuTenpo")

'20071031弥富Add_start
	apintUnit = request("rdoUnit")
	apstrSessionID = session.SessionID 'セッションID
	apstrNowTime = cfSetDatetime
	apintChgPage = request("selPage")
	apstrKigyoName = Session("wk_ComName")
	if request("selKyakuso") ="" then
		apstrKyakusoCD = "NOSELECT"
	else
		apstrKyakusoCD = request("selKyakuso")
	end if
	if request("selArea") = "" then
		apstrAreaCD = "NOSELECT"
	else
		apstrAreaCD = request("selArea")
	end if 
	if request("selTiiki") = "" then
		apstrTiikiCD = "NOSELECT"
	else
		apstrTiikiCD = request("selTiiki")
	end if
	if request("selSettei") = "" then
		apstrSetteiCD = "NOSELECT"
	else
		apstrSetteiCD = request("selSettei")
	end if	

	select case agintASort
	case 0
		apstrSyouKou = "昇順"
	case 1
		apstrSyouKou = "降順"
	end select
	select case agintSort
	case 0
		apstrSyuturyokujun = "氏名順"
	case 1
		apstrSyuturyokujun = "Ｒ順"
	case 2
		apstrSyuturyokujun = "Ｆ順"
	case 3
		apstrSyuturyokujun = "Ｍ順"
	case 4
		apstrSyuturyokujun = "総合順"
	end select	

'20071031弥富Add_end


	'対象企業取得
	select case ccur(Request("selKigyo"))
	case -99 
		'店舗選択あり
		if agintKokyakuTenpo <> "0" then
			apTaisyoKigyo = split(cstr(Clng(left(trim(agintKokyakuTenpo),8))) ,", ")	
		else
			'企業選択なし→全企業対象
			apTaisyoKigyo = split(Request("hidAllKigyoCd"),", ")
		end if
	case ccur(aglngKigyoCD)
		'自企業
		apTaisyoKigyo = split(Request("aglngKigyoCD"),", ")	
	case else	
		'選択企業が対象
		apTaisyoKigyo = split(Request("selKigyo"),", ")
	end select
	'対象企業ごとに処理
	apintDataFlg = 0
	for xIdx = 0 to ubound(apTaisyoKigyo)
		'SQL作成
		call afSetSQL(apTaisyoKigyo(xIdx))
		
		'L_顧客情報操作管理F　登録
		call asInsLogKokyaku(apstrNowTime, apstrWhere) 

		if afInsWork = false then 
			call asHyoujiHTML
			exit sub	
		end if
	
	next
	if PG_KANSHI = "ON" Then
		' 操作監視履歴意終了を出力
		call cfSrchWriteEndLog(false, apstrNowTime)
	end If

'設定「確認」ボタン押下時
else
	apstrSessionID = session.SessionID 'セッションID
	apstrNowTime = request("hidSakuseiNitiji")
	apintChgPage = request("selPage")
	agintSort = request("rdoSort")
	agintASort = request("rdoAsort")
	apintUnit = request("rdoUnit")
end if

	call afOpenRpt()
	
end sub

function afSetSQL(byval vKigyoCd)
'************************************************************************
'*  関数名　　: function afSetSQL() 
'*  版数　　　: 002
'*  機能概要　: SQL文作成
'*  引数　　　: 対象企業CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'************************************************************************
Dim apSelect
Dim xSQL
Dim xTemp
Dim xSetteiNo
Dim xIdx

'20071031弥富Add_start
Dim xIdxKyakuso
Dim xIdxArea
Dim xIdxTiiki
Dim xIdxSettei
Dim xKobetuSql
'20071031弥富Add_End

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim xlngJskTenpoCnt
Dim xarrJskTenpoTbl()

	afSetSQL = false

on error resume next
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCD, agstrTenpoCd, agstrKigyoKbn, "I_顧客", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afSetSQL(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		apHyoujiMsg = "データベースエラー（管理者に確認してください）"
		call asHyoujiHTML()
		Exit Function
	End If
	
	'個別設定抽出用sql　選択されたもののうちで、設定cdの一番小さいものとjoin
	if instr(apstrSetteiCD,"NOSELECT") = 0 Then

		xTemp = Split(apstrSetteiCD,", ")
	
		for xIdx = 0 to ubound(xTemp)
			xKobetuSql = xKobetuSql & " when I_顧客実績.個別分析設定" & xTemp(xIdx) & "=1 then " & xTemp(xIdx)    
		next 

	else '選択無し
		
		for xIdx = 1 to 10
			xKobetuSql = xKobetuSql & " when I_顧客実績.個別分析設定" & xIdx & "=1 then " &  xIdx    
		next 

	end if
		
	
'20071031弥富Mod_start
	apSelect = "select "
	apSelect = apSelect & "'" & apstrSessionID & "'as SESSIONID, "
	apSelect = apSelect & "'" & apstrNowTime & "'as 作成日時"
	apSelect = apSelect & ",I_顧客.企業CD"
	apSelect = apSelect & ",I_顧客.店舗CD"
	apSelect = apSelect & ", " & xstrItemTenpoNM & " AS 店舗名称 "
	apSelect = apSelect & ",'" & apstrSyuturyokujun & "'as 出力順,'" & apstrSyouKou & "' as 昇順降順 "
	apSelect = apSelect & ",I_顧客.顧客CD as 顧客番号,I_顧客.ｶﾅ氏名 "
	apSelect = apSelect & ",case when I_顧客.氏名= '' or  I_顧客.氏名 is null then I_顧客.ｶﾅ氏名 else I_顧客.氏名 end "
	apSelect = apSelect & ",CASE WHEN I_顧客.性別 = 0 THEN '男性' when I_顧客.性別 = 1 THEN '女性' else '' END AS 性別 "
	apSelect = apSelect & ",I_顧客.生年月日,CASE WHEN I_顧客.世帯主区分 = 0 THEN '' ELSE '世帯主' END AS '世帯主区分' "
	apSelect = apSelect & ",M_客層.客層名称 as 客層,I_顧客.電話番号,case when I_顧客.記念日 = '99/99' then '99/99' else I_顧客.記念日 end as 記念日 "
	apSelect = apSelect & ",I_顧客.郵便番号,I_顧客.住所 "
	apSelect = apSelect & ",I_顧客.会社名,I_顧客.部署,I_顧客.肩書,I_顧客.ﾒｰﾙｱﾄﾞﾚｽ,M_社員.氏名 as 担当者名 "
	apSelect = apSelect & ",M_店舗.店舗名称,I_顧客実績.来店日,I_顧客実績.来店人数累計 "
	apSelect = apSelect & ",I_顧客実績.Rﾗﾝｸ as Ｒ,I_顧客実績.Fﾗﾝｸ as Ｆ,I_顧客実績.Mﾗﾝｸ as Ｍ,I_顧客実績.RFM総合ﾗﾝｸ as 総合 "
	apSelect = apSelect & ",isnull(M_顧客分析個別設定.分析設定名称,M_顧客分析個別設定_本部.分析設定名称) as 分析設定名称 "
	apSelect = apSelect & ",I_顧客.ﾒﾓ "
	apSelect = apSelect & ",M_店舗住所.ｴﾘｱCD as ｴﾘｱCD,M_店舗住所.ｴﾘｱ名称 as ｴﾘｱ名称 ,M_店舗住所.地域CD as 地域CD ,M_店舗住所.地域名称 as 地域名称 "

	apSelect = apSelect & ", " & xstrItemKigyoCD_L   & " AS 企業CDL "
	apSelect = apSelect & ", " & xstrItemKigyoNM_L   & " AS 企業名称L "
	apSelect = apSelect & ", " & xstrItemKigyoDisp_R & " AS 企業表示R "
	
'20071031弥富Mod_end

	agstrSQL = apSelect & "from (select I_顧客.*,M_店舗.店舗名称 from I_顧客 left join M_店舗 on I_顧客.企業CD = M_店舗.企業CD and I_顧客.店舗CD = M_店舗.店舗CD) as I_顧客 "
	agstrSQL = agstrSQL & "left join I_顧客実績 "
	agstrSQL = agstrSQL & "  on  I_顧客.企業CD = I_顧客実績.企業CD " 
	agstrSQL = agstrSQL & "  and I_顧客.店舗CD = I_顧客実績.店舗CD "
	agstrSQL = agstrSQL & "  and I_顧客.顧客CD = I_顧客実績.顧客CD "
	agstrSQL = agstrSQL & "left join M_店舗 "
	agstrSQL = agstrSQL & "  on  I_顧客実績.企業CD = M_店舗.企業CD "
	agstrSQL = agstrSQL & "  and I_顧客実績.来店店舗 = M_店舗.店舗CD " 
	agstrSQL = agstrSQL & "left join M_社員 "
	agstrSQL = agstrSQL & "  on  I_顧客.企業CD = M_社員.企業CD "
	agstrSQL = agstrSQL & "  and I_顧客.担当者CD = M_社員.社員CD " 
	agstrSQL = agstrSQL & "left join M_企業 "
	agstrSQL = agstrSQL & "  on I_顧客.企業CD = M_企業.企業CD "
	
	'客層join
	agstrSQL = agstrSQL & "left join "
	agstrSQL = agstrSQL & "   (select I_顧客.企業CD,I_顧客.店舗CD,I_顧客.顧客CD,"
	agstrSQL = agstrSQL & "    min(I_顧客客層.客層CD) as 客層CD from I_顧客"
	agstrSQL = agstrSQL & "    left join I_顧客客層"
	agstrSQL = agstrSQL & "      on  I_顧客.企業CD = I_顧客客層.企業CD "
    agstrSQL = agstrSQL & "      and I_顧客.店舗CD = I_顧客客層.店舗CD "
    agstrSQL = agstrSQL & "      and I_顧客.顧客CD = I_顧客客層.顧客CD "
    
    if instr(apstrKyakusoCD,"NOSELECT")	 = 0 Then '客層絞込み有り
		agstrSQL = agstrSQL & "        where I_顧客客層.客層CD in (" & apstrKyakusoCD & ") "
	end if
	agstrSQL = agstrSQL & "    group by I_顧客.企業CD,I_顧客.店舗cd,I_顧客.顧客CD "
	agstrSQL = agstrSQL & "    ) I_顧客客層 "
	agstrSQL = agstrSQL & "  on  I_顧客.企業CD = I_顧客客層.企業CD "
	agstrSQL = agstrSQL & "  and I_顧客.店舗CD = I_顧客客層.店舗CD "
	agstrSQL = agstrSQL & "  and I_顧客.顧客CD = I_顧客客層.顧客CD "
	agstrSQL = agstrSQL & "left join M_客層 "
	agstrSQL = agstrSQL & "  on  I_顧客客層.企業CD = M_客層.企業CD " 
	agstrSQL = agstrSQL & "  and I_顧客客層.客層CD=M_客層.客層CD "
	
	'住所join
	agstrSQL = agstrSQL & "left join "
	agstrSQL = agstrSQL & "   (SELECT M_店舗住所.*,M_ｴﾘｱ.ｴﾘｱ名称 FROM M_店舗住所 "
	agstrSQL = agstrSQL & "          left join M_ｴﾘｱ on M_店舗住所.企業CD = M_ｴﾘｱ.企業CD "
	agstrSQL = agstrSQL & "               AND M_店舗住所.店舗CD = M_ｴﾘｱ.店舗CD "
	agstrSQL = agstrSQL & "               and M_店舗住所.ｴﾘｱCD = M_ｴﾘｱ.ｴﾘｱCD) M_店舗住所 "
	agstrSQL = agstrSQL & "  on  I_顧客.企業CD = M_店舗住所.企業CD " 
	agstrSQL = agstrSQL & "  and I_顧客.店舗CD = M_店舗住所.店舗CD "
	agstrSQL = agstrSQL & "  and I_顧客.地域CD = M_店舗住所.地域CD "

	'個別設定join
	agstrSQL = agstrSQL & "left join M_顧客分析個別設定 "
	agstrSQL = agstrSQL & "  on I_顧客実績.企業CD = M_顧客分析個別設定.企業CD "
	agstrSQL = agstrSQL & "  and I_顧客実績.店舗CD = M_顧客分析個別設定.店舗CD "
	agstrSQL = agstrSQL & "  and M_顧客分析個別設定.設定番号 = case " & xKobetuSql & " end "
	
	agstrSQL = agstrSQL & "left join M_顧客分析個別設定 M_顧客分析個別設定_本部 "
	agstrSQL = agstrSQL & "  on I_顧客実績.企業CD = M_顧客分析個別設定_本部.企業CD "
	agstrSQL = agstrSQL & "  and M_顧客分析個別設定_本部.店舗CD =1 "
	agstrSQL = agstrSQL & "  and M_顧客分析個別設定_本部.設定番号 = case " & xKobetuSql & " end "

	agstrSQL = agstrSQL & xstrJoinSql
	
	'絞込条件
	'apstrWhere = " where I_顧客.企業CD = " & vKigyoCd
	apstrWhere = " where 1 = 1 "

	if agintKokyakuCD <> "" then
		apstrWhere = apstrWhere & " AND I_顧客.顧客CD = " & agintKokyakuCD
	end if
	if cstr(agintHoujinKojin) <> "NOSELECT" then
		apstrWhere = apstrWhere & " AND I_顧客.法人個人区分 = " & agintHoujinKojin
	end if
	if IsDate(agstrBirthFrom) = true and request("txtBirthYearFrom") <> "" then
		apstrWhere = apstrWhere & " AND I_顧客.生年月日 >= '" & agstrBirthfrom & "'"
		apstrWhere = apstrWhere & " and I_顧客.生年月日 <> '9999/99/99' "
	end if
	if IsDate(agstrBirthTo) = true and request("txtBirthYearTo") <> "" then
		apstrWhere = apstrWhere & " AND I_顧客.生年月日 <= '" & agstrBirthTo & "'"
	end if
	if agintSeibetu <> "NOSELECT" then
		apstrWhere = apstrWhere & " AND I_顧客.性別 = " & agintSeibetu
	end if
	if agintSetai <> 0 then
		apstrWhere = apstrWhere & " AND I_顧客.世帯主区分 = " & agintSetai
	end if

	'記念日
	if agstrKinenFrom <> "00/00" and agstrKinenTo <> "00/00" Then
		if agstrKinenFrom > agstrKinenTo Then

		apstrWhere = apstrWhere & " AND (I_顧客.記念日 between '" & agstrKinenFrom & "' and '12/31'"
		'apstrWhere = apstrWhere & " OR I_顧客.企業CD = " & aglngKigyoCD
		apstrWhere = apstrWhere & "   or I_顧客.記念日 between '01/01' and '" & agstrKinenTo & "')"

		else 
		
		apstrWhere = apstrWhere & " AND I_顧客.記念日 between '" & agstrKinenFrom & "' and '" & agstrKinenTo & "'"
		'apstrWhere = apstrWhere & " AND I_顧客.記念日 <= '" & agstrKinenTo & "'"

		end if
	else
		if agstrKinenFrom <> "00/00" then
			apstrWhere = apstrWhere & " AND I_顧客.記念日 between '" & agstrKinenFrom & "' and '12/31'"
			'apstrWhere = apstrWhere & " AND I_顧客.記念日 >= '" & agstrKinenFrom & "'"
		end if
		if agstrKinenTo <> "00/00" then
			apstrWhere = apstrWhere & " AND I_顧客.記念日 <= '" & agstrKinenTo & "'"
			
		end if
	end if

	if agintTanjyoM <> 0 then
		apstrWhere = apstrWhere & " AND I_顧客.生年月日 LIKE '%/" & right("00" & agintTanJyoM,2) & "/%'"
	end if
	if agintTantosyaCD <> "" then
		apstrWhere = apstrWhere & " AND I_顧客.担当者CD = " & agintTantosyaCD
	end if
	if agintKokyakuTenpo <> "0" then
		apstrWhere = apstrWhere & " AND I_顧客.企業CD = " & Clng(left(trim(agintKokyakuTenpo),8))
		apstrWhere = apstrWhere & " AND I_顧客.店舗CD = " & clng(right(trim(agintKokyakuTenpo),4))		
	else
		'店舗 選択なし
		if vKigyoCd = aglngKigyoCD then '自企業以外のとき
			'紐づく全店舗で抽出
			apstrWhere = apstrWhere & " AND RIGHT('0000000' + CONVERT(VARCHAR,I_顧客.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,I_顧客.店舗CD),4) IN "	
			apstrWhere = apstrWhere & " (select RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) from M_店舗 where 企業CD=" & vKigyoCd & ") " 
		else
			apstrWhere = apstrWhere & " AND RIGHT('0000000' + CONVERT(VARCHAR,I_顧客.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,I_顧客.店舗CD),4) IN "	
			apstrWhere = apstrWhere & " (select RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) from M_店舗 where 企業CD=" & vKigyoCd & " and FCｻﾞｰ企業CD=" & aglngKigyoCD & ") " 
		end if 
	end if
	
	if agstrJyusyo <> "" then
		apstrWhere = apstrWhere & " AND I_顧客.住所 LIKE '%" & agstrJyusyo & "%'"
	end if
	if agintTenpoCD <> "0" then
		apstrWhere = apstrWhere & " AND I_顧客実績.企業CD = " & Clng(left(trim(agintTenpoCD),8))
		apstrWhere = apstrWhere & " AND I_顧客実績.来店店舗 = " & clng(right(trim(agintTenpoCD),4))
	end if
	
	if IsDate(agstrSaishin) = true then
		if agintRaiten = 0 then
			apstrWhere = apstrWhere & " AND I_顧客実績.来店日 < '" & agstrSaishin & "'"
		else
			apstrWhere = apstrWhere & " AND I_顧客実績.来店日 >= '" & agstrSaishin & "'"
		end if
	end if
	
	if aglngKaisu <> "" then
		apstrWhere = apstrWhere & " AND I_顧客実績.回数 >= " & aglngKaisu
	end if
	if aglngKingaku <> "" then
		apstrWhere = apstrWhere & " AND I_顧客実績.金額 >= " & aglngKingaku
	end if
	if aglngNinzu <> "" then
		apstrWhere = apstrWhere & " AND I_顧客実績.来店最大人数 >= " & aglngNinzu
	end if
	if agintR <> 0 then
		apstrWhere = apstrWhere & " AND I_顧客実績.Rﾗﾝｸ >= " & agintR
	end if
	if agintF <> 0 then
		apstrWhere = apstrWhere & " AND I_顧客実績.Fﾗﾝｸ >= " & agintF
	end if
	if agintM <> 0 then
		apstrWhere = apstrWhere & " AND I_顧客実績.Mﾗﾝｸ >= " & agintM
	end if
	if agintRFm <> 0 then
		apstrWhere = apstrWhere & " AND I_顧客実績.RFM総合ﾗﾝｸ >= " & agintRFM
	end if

	'客層条件
	if instr(apstrKyakusoCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND I_顧客客層.客層CD in (" & apstrKyakusoCD & ") "
	end if

	'エリア条件
	if instr(apstrAreaCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND M_店舗住所.ｴﾘｱCD in (" & apstrAreaCD & ") "
	end if

	'地域条件
	if instr(apstrTiikiCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND M_店舗住所.地域CD in (" & apstrTiikiCD & ") "
	end if

	'設定条件
	if instr(apstrSetteiCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND case when M_顧客分析個別設定.設定番号 is not null "
		apstrWhere = apstrWhere & "          then M_顧客分析個別設定.設定番号 "
		apstrWhere = apstrWhere & "			 else M_顧客分析個別設定_本部.設定番号 end"
		apstrWhere = apstrWhere & "     in (" & apstrSetteiCD & ") "
	end if
	
	agstrSQL = agstrSQL & apstrWhere
	
	afSetSQL = true
	
end function

function afInsWork()
'************************************************************************
'*  関数名　　: function afInsWork() 
'*  版数　　　: 001
'*  機能概要　: ワーク挿入
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/31 Ver 001 版数を001とする  by 弥富
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xFCKigyoCd	'FC企業CD
	Dim xCnt        '処理件数

On error Resume Next

'objConn.BeginTrans
	afInsWork = false
	xSql = "INSERT INTO SVI_顧客台帳 ([SESSIONID],[作成日時],[企業CD], [店舗CD],[店舗名称],[出力順],[昇順降順],[顧客番号],"
	xSql = xSql & "[ｶﾅ氏名],[氏名],[性別],[生年月日],[世帯主区分],"
	xSql = xSql & "[客層],[電話番号],[記念日],[郵便番号],[住所],[会社名],"
	xSql = xSql & "[部署],[肩書],[ﾒｰﾙｱﾄﾞﾚｽ],[担当者],[最新来店店舗],"
	xSql = xSql & "[最新来店日],[人数累計],[Ｒ],[Ｆ],[Ｍ],"
	xSql = xSql & "[総合],[個別設定],[備考],[ｴﾘｱCD],[ｴﾘｱ名称],"
	xSql = xSql & "[地域CD],[地域名称], "
	xSql = xSql & "[企業CDL],[企業名称L],[企業名称R]) "
	
	xSql = xSql & agstrSQL
'	xCnt=0 '初期化
	'Sql実行
	objConn.execute xSql,xCnt
	'エラー
	if ERR.NUMBER = 0 then
		if xCnt = 0 then
			'apHyoujiMsg = "該当データはありませんでした"
			'exit function
		end if
	else
		'ｴﾗｰﾛｸﾞ
'		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'objConn.RollbackTrans
		call csOutputLogTxt(err.number, "crw.asp:" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		'データベース接続解除
'		call cfCloseDatabase
		apHyoujiMsg = "処理がタイムアウトになりました時間をおいて再度実行してください"
'		call asHyoujiHTML()
		exit function
	end if
	
	'ｺﾐｯﾄ
'	objConn.CommitTrans	

	afInsWork = True

end function

sub afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 002
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'*            : Rev 16.4.4 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim xSql
Dim xobjSvf					'帳票エンジン
	
	select case apintChgPage
	case 0
		apChgKey = "店舗CD"
	case 1
		apChgKey = "ｴﾘｱCD"
	case 2
		apChgKey = "地域CD"
	end select

	on error resume next

	'ワーク抽出ＳＱＬ
	'ワーク抽出ＳＱＬ
	xSql = "SELECT *"
	select case apintChgPage
	case 0
		xSql = xSql & ", RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4) AS 改ページキー"
	case 1
		xSql = xSql & ", ｴﾘｱCD AS 改ページキー"
	case 2
		xSql = xSql & ", 地域CD AS 改ページキー"
	end select
	xSql = xSql & " FROM SVI_顧客台帳 "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apstrNowTime & "'"
	
	dim xSort
	select case agintASort
	case 0
		xSort = " asc "
	case 1
		xSort = " desc "
	end select
	
	
	select case apintUnit
	case 0
		xSql = xSql & " order by 店舗CD "
	case 1
		xSql = xSql & " order by 店舗CD,ｴﾘｱCD "
	case 2
		xSql = xSql & " order by 店舗CD,ｴﾘｱCD,地域CD"
	end select

	select case agintSort
	case 0
		xSql = xSql & " , ｶﾅ氏名" & xSort
	case 1
		xSql = xSql & " , Ｒ " & xSort
	case 2
		xSql = xSql & " , Ｆ " & xSort
	case 3
		xSql = xSql & " , Ｍ " & xSort
	case 4
		xSql = xSql & " , 総合" & xSort
	end select

		objRS.Open xSql,objConn
		if err<>0 then
			call csOutputLogTxt(err.number, "crw.asp:" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apHyoujiMsg = "処理がタイムアウトになりました時間をおいて再度実行してください"
			call asHyoujiHTML()
			call cfCloseDatabase  
			exit sub
		end if	
		if objRS.eof or objRS.bof then
			objRs.close			  '該当データ無し
			apHyoujiMsg = "検索データはありませんでした"
			call asHyoujiHTML()
			call cfCloseDatabase  
			exit sub

		end if
	
	call csSetPGSTATUS_Bar(10)

	
'SVF作成
'★★★★ここから★★★★★
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gir250.xml"
	xobjSvf.AddItemAssign "改頁区分", apintChgPage

	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF_gir252(True,"frmKakunin.submit();")
        'プレビュー押下時
        If request("hidSakuseiNitiji") = "" Then
            'データ取得成功時アクセスログの出力
            Call csWriteAccessLogSuccessCount("顧客台帳", objRS.RecordCount)
        End If
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

'    '★★★★ここまで★★★★★

	'DB接続解除
	call cfCloseDatabase
end sub



Sub asInsLogKokyaku(vSysTime,vSyori) 
'************************************************************************
'*  関数名      : asInsLogKokyaku()
'*  版数        : 001
'*  機能概要    : L_顧客情報操作管理F登録
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2008/02/19 Rev 7.11.30 新規作成 by 大庭
'************************************************************************
Dim xSql
dim xShori
dim xCnt

on error resume next

	xShori = replace(replace(replace(vSyori,"'","$"),", ",","),"  "," ")
	xShori = leftb(xShori,2000)

	xSql = "INSERT INTO L_顧客情報操作管理F"
	xSql = xSql & " (SESSIONID,操作日時,ﾊﾟﾀｰﾝID,ProgramID,企業CD,ﾕｰｻﾞID,操作内容,処理内容,ﾊﾟﾀｰﾝ名称,ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ名) "
	xSql = xSql & " VALUES ("
	xSql = xSql & "'" & session.SessionID & "'"
	xSql = xSql & ",'" & vSysTime & "'"
	xSql = xSql & ",0"
	xSql = xSql & ",'" & Session("PROCID") & "'"
	xSql = xSql & "," & Session("ComCD") 
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'顧客台帳表示'"
	xSql = xSql & ",'" & xShori & "'"
	xSql = xSql & ",''"
	xSql = xSql & ",'')"

	objConn.execute xSql,xCnt
	
	if ERR.NUMBER<>0 then
		call csOutputLogTxt(err.number, "asInsLogKokyaku(crw.asp):" & err.Description & "【SQL】" & xSql , "Error", Session("PROCID"))
		on error goto 0
		exit sub
	end if
	
end sub

'***********************************************
' ActiveX Viewer コントロール用のコードをHTMLに送ります。(共通ASP使用版)SVF対応
'***********************************************
Sub SendActiveXHTML_PDF_gir252(apSubwin,apProc)
	Dim s

	call csSetCookie	'クッキー作成関数の呼び出し
	call csGetCookie	'クッキー取得関数の呼び出し
	call csMakeConfigActiveX(apProc)	'帳票設定画面の作成
	
	s = s + "<body>"
	'作成日時をセット
	s = s + "<form name = frmKakunin target = _self action = crw.asp method = post>"
	s = s + "<input type = hidden name = hidSakuseiNitiji value = '" & apstrNowTime & "'>"		
	s = s + "<input type = hidden name = selPage value = '" & apintChgPage & "'>"       
	s = s + "</form>"		

	if apSubwin then
		s = s + "<input type=button value='閉じる' style='WIDTH: 90px' onclick='parent.close()' id=button1 name=button1>"
	end if
	if apProc <> "" then
		s = s + "<div id=ss align=right>"
		s = s + "<span id=divconf align=right>"
		s = s + "<a href='javascript:makeConfig();initSyori();'>設　定</a></span></div>"
	end if
	s = s + "<OBJECT ID='arv' WIDTH=100% HEIGHT=95%"
	s = s + " CLASSID='CLSID:CA8A9780-280D-11CF-A24D-444553540000'"
	s = s + "data=""" + "/temprdf/" + fname + Chr(34) + Chr(13) & Chr(10)
	s = s + "</OBJECT>"
	s = s + "</DIV>"
	s = s + "<P>" + Chr(13) & Chr(10)

	s = s + "<SCRIPT LANGUAGE='VBScript'>" + Chr(13) & Chr(10)
	s = s + "<!--" + Chr(13) & Chr(10)
	s = s + "Sub window_onLoad()" + Chr(13) & Chr(10)
	s = s + "arv.Printer.RenderMode = 1" + Chr(13) & Chr(10)
	s = s + "End Sub" + Chr(13) & Chr(10)
	s = s + "-->" + Chr(13) & Chr(10)
	s = s + "</SCRIPT>" + Chr(13) & Chr(10) + Chr(13) & Chr(10)

	Call Response.Write(s)


End Sub

Sub asHyoujiHTML()
'************************************************************************
'*  関数名　　: Sub asDataNone_HTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/21 Ver 001 版数を001とする  by みやぎ
'************************************************************************
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()


	'HTML作成
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red"><%=apHyoujiMsg%></font></strong>
	<p>
	<form target="RptFrame" id=form1 name=form1>
	<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub
%>

<script language="javascript">
function asCloseWin()
    {
        top.window.close();
    }
</script>

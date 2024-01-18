<%@ Language=VBScript %>
<% Option Explicit %>
<% Response.Buffer = True %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_const.asp"-->			<% '定数定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_message.asp"-->		<% '文言定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_core.asp"-->	<% 'VBScript標準関数ファイル（コア機能） %>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: ﾀﾞｳﾝﾛｰﾄﾞ項目選択
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/21 Ver 001 版数を001とする  by 山村
'*                : 2006/02/06 Ver 002 勤怠集計DL対応  by toho大森
'*                : 2008/01/31 Rev 8.1.31 管理者のみ範囲指定：過去10年できるよう修正 by M.Iiduka
'*                : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*                : 2011/03/29 Rev 11.3.29 発注テーブル対応 by 宮本
'*                : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*                : Rev 12.11.26 ﾊﾞｸﾞ修正（PT T-Point対応） by 高木
'*                : Rev 15.5.27 ｼﾞｰ、SVR機能にて管理対象店舗以外のﾃﾞｰﾀもDLされるバグ対応 by 高木
'*                : Rev 16.2.22  No.15_087 ＣＳＶＤＬのＤＬ項目追加 by 高木
'*                : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                : Rev 17.4.6  No.17_017 汎用CSVダウンロードの制御 DL件数チェック追加 by 樋野
'*                : Rev 19.3.7  仕入先ログイン時、 「全選択」「全選択解除」ボタンを表示 by 末永
'*                : Rev 19.8.28 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 鈴木
'*                : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'*                : Rev 24.1.17 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 山下
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();

    function asSetValue(apintIdx){
        if (frmDownLoad.hidField.length>1){
            if (frmDownLoad.chkField[apintIdx].checked){
                frmDownLoad.hidField[apintIdx].value=frmDownLoad.chkField[apintIdx].value;}
            else{
                frmDownLoad.hidField[apintIdx].value=0;}}
        else{
            if (frmDownLoad.chkField.checked){
                frmDownLoad.hidField.value=frmDownLoad.chkField.value;}
            else{
                frmDownLoad.hidField.value=0;}}
    }
    <%	if cint(Request("hidGetuKbn"))=0 then	%>		
    function asSetDate(){
        frmDownLoad.hidDayFrom.value=frmDownLoad.selYear[0].value + '/' + frmDownLoad.selMonth[0].value + '/' + frmDownLoad.selDay[0].value;
        frmDownLoad.hidDayTo.value=frmDownLoad.selYear[1].value + '/' + frmDownLoad.selMonth[1].value + '/' + frmDownLoad.selDay[1].value;
    }
    <%	else	%>
    function asSetDate(){
        frmDownLoad.hidDayFrom.value=frmDownLoad.selYear[0].value + '/' + frmDownLoad.selMonth[0].value;
        frmDownLoad.hidDayTo.value=frmDownLoad.selYear[1].value + '/' + frmDownLoad.selMonth[1].value;
    }
    <%	end if	%>
    function afSentaku(xidx,xcombo){
        var xLoop=document.frmDownLoad.hidKoumokusu.value;
        var i=0;
            if (frmDownLoad.hidField.length>1){
                if (xidx==0){
                    while (i<xLoop){
                        document.frmDownLoad.chkField[i].checked = false;
                        asSetValue(i);
                        i++;
    }
                    if (xcombo!=2&&xcombo!=0&&xcombo!=4){
                        document.frmDownLoad.chkTiku.checked=false;
                        document.frmDownLoad.chkGyo.checked=false;
                        document.frmDownLoad.chkTenpo.checked=false;
                        document.frmDownLoad.chkShiiresaki.checked=false;
                        document.frmDownLoad.chkBumon.checked=false;
                        document.frmDownLoad.chkKigyoShokuzai.checked=false;
    }
    }else{
                    while (i<xLoop){
                        document.frmDownLoad.chkField[i].checked = true;
                        asSetValue(i);
                        i++;
    }
                    if (xcombo!=2&&xcombo!=0&&xcombo!=4){
                        document.frmDownLoad.chkTiku.checked = true;
                        document.frmDownLoad.chkGyo.checked = true;
                        document.frmDownLoad.chkTenpo.checked = true;
                        document.frmDownLoad.chkShiiresaki.checked = true;
                        document.frmDownLoad.chkBumon.checked = true;
                        document.frmDownLoad.chkKigyoShokuzai.checked = true;
    }
    }
    }else{
                if (xidx==0){
                    document.frmDownLoad.chkField.checked = false;
                    asSetValue(0);
                    if (xcombo!=2&&xcombo!=0&&xcombo!=4){
                        document.frmDownLoad.chkTiku.checked=false;
                        document.frmDownLoad.chkGyo.checked=false;
                        document.frmDownLoad.chkTenpo.checked=false;
                        document.frmDownLoad.chkShiiresaki.checked=false;
                        document.frmDownLoad.chkBumon.checked=false;
                        document.frmDownLoad.chkKigyoShokuzai.checked=false;
    }
    }else{
                    document.frmDownLoad.chkField.checked = true;
                    asSetValue(0);
                    if (xcombo!=2&&xcombo!=0&&xcombo!=4){
                        document.frmDownLoad.chkTiku.checked = true;
                        document.frmDownLoad.chkGyo.checked = true;
                        document.frmDownLoad.chkTenpo.checked = true;
                        document.frmDownLoad.chkShiiresaki.checked = true;
                        document.frmDownLoad.chkBumon.checked = true;
                        document.frmDownLoad.chkKigyoShokuzai.checked = true;
    }
    }
    }
    }
        //-->
</script>
	
<%	
Dim agstrTblNm		'ﾃｰﾌﾞﾙ名称
Dim agstrKeyNm		'ﾃｰﾌﾞﾙKEY
Dim aglngCnt		'ﾃﾞｰﾀ件数
Dim agstrField()	'ﾀﾞｳｳﾝﾛｰﾄﾞ項目
Dim agSearchKey		'検索キー
Dim agSearchKey2	'検索キー2(0:仕入先,企業 1:営業所,店舗)
Dim agGetuKbn		'月日区分(0:日付,1:月度)
Dim agstrWhere
Dim aglngKigyoCd	'ﾛｸﾞｲﾝ企業
Dim aglngTenpoCd	'ﾛｸﾞｲﾝ店舗 → 店舗ユーザはマスタDL不可とする－Ver 4.6.22
Dim agintComType	'利用区分
Dim agstrSessionID
Dim agstrKoushin
Dim agChkExe
Dim agFcSeeKigyoCd	'FCｼﾞｰ企業

Dim ReadDirectory	'読み込みファイル格納ディレクトリ
DIM FileNm			'ダウンロード対象ファイル名
dim objBASP
dim Buffer
Dim FSO				'FileSystemObject
Dim aglngTotalData

Dim agstrFirst()
Dim agstrReFirst()
Dim agstrSecond()
Dim agstrReSecond()
Dim agstrThird()
Dim agstrReThird()
Dim agstrKamoku()
Dim agintComboKbn
Dim agstrTaisyo
Dim agstrFileNm
Dim agintSyukeiFlg
Dim agstrTenpoData
Dim agintSyukeiCD
Dim agstrComboName()
Dim aglngComboCnt
Dim agstrSyukeiChk()
Dim agstrSyukeiComboName
Dim agintHacchukbn        '発注区分
Dim agintYobikbn          '曜日区分
Dim apPrivateInfoFlg      '個人情報含有区分
Dim apOfficialName        '正式名称
Dim apFileLineCount       'ﾌｧｲﾙ行数

Const CHOAI_KBN = 4       '利用区分(帳合)

	'メイン
	call asMain
	
sub asMain()
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Request("selSerKigyo")
	if aglngKigyoCd="" then
		aglngKigyoCd = Session("Wk_ComCD")
	else	
		agFcSeeKigyoCd = Session("Wk_ComCD")
	end if
	
	aglngTenpoCd = cint(Session("wk_BrcCD"))	'店舗ユーザはマスタDL不可とする－Ver 4.6.22
	agintComType = cint(Session("Wk_ComType"))
	
	agstrTblNm   = Request("hidTblNm")
	agSearchKey  = Request("hidSearchKey")
	agSearchKey2 = Request("hidSearchKey2")
	agGetuKbn    = Request("hidGetuKbn")
	
	agstrSessionID   = request("hidSessionID")
	agstrKoushin     = request("hidsakusei")
	agstrFileNm      = request("hidFileNm")
	agintHacchukbn   = request("hidHacchukbn")         '発注区分
	agintYobikbn     = request("hidYobikbn")           '曜日区分
	apPrivateInfoFlg = request("hidPrivateInfoFlg")    '個人情報含有区分
	apOfficialName   = request("hidOfficialName")      '正式名称
	apFileLineCount  = request("hidFileLineCount")     'ﾌｧｲﾙ行数
	
	'仕入先起動時はコンボ区分は０
	if agintComType=cint(CON_SIIRE) then
		agintComboKbn = 0
	else
		agintComboKbn = request("hidCombokbn")
	end if

    if Request("hidKeyNm") = 3 then
    '帳合仕入先の場合
        agintComType = CInt(CHOAI_KBN)
    end if
	
	agintSyukeiFlg = request("rdoSyukei")
	agintSyukeiCD = request("selSyukei")
	
	select case cint(Request("hidKeyNm"))
	case 1
		agstrKeyNm = "企業CD"
	case 2
		if agstrTblNm = "M_業者企業食材" then
			agstrKeyNm = "業者CD"
		else
			if agstrTblNm = "M_業者企業食材_店舗毎" then
				agstrKeyNm = "食材ID"
			else
				agstrKeyNm = "仕入先CD"
			end if
		end if
	case 3
        agstrKeyNm = "帳合仕入先CD"
	case else 
		agstrKeyNm = null
	end select
	
	select case Request("hidDownLoad")
	case 0	'フィールドデータ
		if not(asGetField) then exit sub		'ﾌｨｰﾙﾄﾞﾃﾞｰﾀ取得 	
		call asEditHTML		'表示
	case 1	'SQL文発行・Exeキック
        If apPrivateInfoFlg = "1" Then '個人情報を含むテーブル参照の場合
            'データ取得時アクセスログの出力
            Call csWriteAccessLog("CSVダウンロード【" & apOfficialName &"】")
        End If		
		if not(afMakeWhere) then exit sub
		if not(afMakeSQL) then exit sub
		if not(afExeKick) then exit sub
		call asLoopHTML
	case 2	
		if not(afChkFile) then exit sub
		select case agChkExe
		case 0
			'Exe実行中
			call asLoopHTML
		case 1
			'Exe処理終了
			'ファイルの存在チェック
			if not afExtFile() then
				call asDisplayMsg(10)
			else
                If apPrivateInfoFlg = "1" Then '個人情報を含むテーブル参照の場合
                    'データ取得成功時アクセスログの出力
                    If InStr(agstrFileNm, "M_社員") = 0 Then '従業員情報を含む場合、件数も出力する
                        Call csWriteAccessLogSuccess("CSVダウンロード【" & apOfficialName &"】")
                    Else
                        Call csWriteAccessLogSuccessCount("CSVダウンロード【" & apOfficialName &"】", apFileLineCount)
                    End If
                End If	
				call asBreakHTML
			end if
		case 2
			call asDisplayMsg(20)
		case 3
			call asDisplayMsg(1)
		case else
			call asDisplayMsg(99)
		end select
	case 3
		'CABファイルのダウンロード
		if not(afCSVDL) then 
			call asDisplayMsg(99)
		end if
	end select
		
end sub
%>
<%
function afMakeSQL()
'************************************************************************
'*  関数名　　: afMakeSQL 
'*  版数　　　: 001
'*  機能概要　: 選択フィールド名称を取得しSQL文を作成する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/13 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*            : Rev 12.11.26 ﾊﾞｸﾞ修正（PT T-Point対応） by 高木
'*            : Rev 15.5.27 ｼﾞｰ、SVR機能にて管理対象店舗以外のﾃﾞｰﾀもDLされるバグ対応 by 高木
'*            : Rev 16.2.22  No.15_087 ＣＳＶＤＬのＤＬ項目追加 by 高木
'*            : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*            : Rev 17.4.6  No.17_017 汎用CSVダウンロードの制御 DL件数チェック追加 by 樋野
'*            : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'*            : Rev 23.06.20 V2A9-488トーホー様買掛システム（1次フェーズ） by 山下
'************************************************************************
Dim apstrGroup
Dim apstrTemp()
Dim apTemp
Dim apintindex
Dim apintidx
Dim apstrSQL
Dim apstrSelect
Dim apintSyukei
Dim apintTaisyo
Dim apstrFrom
Dim apstrKoumoku
Dim apstrOrder
Dim xInnerJoin
Dim xDBResult

	afMakeSQL = false
	
	'選択ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & agstrTblNm & "' " & _
		   "AND dbo.syscolumns.colorder in (" & request("hidField") & ") " & _
		   "ORDER BY dbo.syscolumns.colorder"
		   
	'検索データの取得
	select case cfMkArraySearchData(xStr,aglngCnt,apstrTemp,true)
	case SQL_NG
		Call csOutputLogTxt(err.number, "afMakeSQL(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(2)
		exit function
	end select
	
	apstrKoumoku = ""
	
	if agintSyukeiFlg = 1 then
	'集計無し
		for apintindex = 0 to aglngCnt - 1
		'選択した列数分ループ
			if apintindex = 0 then
				apstrSelect = agstrTblNm & "." & apstrTemp(0,apintindex)
				apstrKoumoku = apstrTemp(0,apintindex)
				'IDだとexcelで開けないため名称変更
				if apstrKoumoku = "ID" then apstrKoumoku = "識別ID"
			else
				apstrSelect = apstrSelect & "," & agstrTblNm & "." & apstrTemp(0,apintindex)
				apstrKoumoku = apstrKoumoku & "," & apstrTemp(0,apintindex)
			end if
		next
	else
	'集計有り
		apintTaisyo	= replace(request("hidSyukeiTaisyo")," ","")
		agstrTaisyo  = split(cstr(apintTaisyo),",",-1,1)
		if apintTaisyo = "0" then
			redim preserve agstrTaisyo(0)
		end if
		
		for apintindex = 0 to aglngCnt - 1
		'列数分ループ
			apintSyukei = 0
			
			for apintidx = 0 to ubound(agstrTaisyo)
				
				if apstrTemp(0,apintindex) = agstrTaisyo(apintidx) then
					apintSyukei = 1
				end if
			next
			
			if apintSyukei = 1 then
				if apintindex = 0 then
					apstrSelect = "SUM(" & apstrTemp(0,apintindex) & ") as " & apstrTemp(0,apintindex)
					apstrKoumoku = apstrTemp(0,apintindex)
				else
					apstrSelect = apstrSelect & "," & "SUM(" & apstrTemp(0,apintindex) & ") as " & apstrTemp(0,apintindex)
					apstrKoumoku = apstrKoumoku & "," & apstrTemp(0,apintindex)
				end if
			else
				if apintindex = 0 then
					apstrGroup = " group by " & agstrTblNm & "." & apstrTemp(0,apintindex)
					apstrOrder = " order by " & agstrTblNm & "." & apstrTemp(0,apintindex)
					apstrSelect = agstrTblNm & "." & apstrTemp(0,apintindex)
					apstrKoumoku = apstrTemp(0,apintindex)
				else
					apstrGroup = apstrGroup & "," & agstrTblNm & "." & apstrTemp(0,apintindex)
					apstrOrder = apstrOrder & "," & agstrTblNm & "." & apstrTemp(0,apintindex)
					apstrSelect = apstrSelect & "," & agstrTblNm & "." & apstrTemp(0,apintindex)
					apstrKoumoku = apstrKoumoku & "," & apstrTemp(0,apintindex)
				end if
			end if
			if apintindex = 0 and apstrKoumoku = "ID" then apstrKoumoku = "識別ID"
		next
	end if
	apstrFrom = ""
	'地区・業態CDのダウンロード対応	2002/06/04 miyagi
	if (agintComType<>cint(CON_SIIRE) Or agintComType<>cint(CHOAI_KBN)) and (agintComboKbn = 1 or agintComboKbn = 3 Or agintComboKbn = 5) then
			
        Select Case Right(Session("PROCID"), 1)
        Case 0
        '本部・店舗ログイン時
            apstrFrom = " inner join M_店舗 "
        Case 1
        'FCジーログイン時
            apstrFrom = " inner join (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 "
        Case 3
        'SVRログイン時
            apstrFrom =""
            apstrFrom = apstrFrom & "INNER JOIN (  "
            apstrFrom = apstrFrom & "    SELECT "
            apstrFrom = apstrFrom & "          M_SVR担当店舗.企業CD "
            apstrFrom = apstrFrom & "         ,M_SVR担当店舗.店舗CD "
            apstrFrom = apstrFrom & "         ,M_店舗.地区CD "
            apstrFrom = apstrFrom & "         ,M_店舗.業態CD "
            apstrFrom = apstrFrom & "         ,M_店舗.店舗名称 "
            apstrFrom = apstrFrom & "    FROM "
            apstrFrom = apstrFrom & "        M_SVR担当店舗 "
            apstrFrom = apstrFrom & "        , M_店舗 "
            apstrFrom = apstrFrom & "    WHERE "
            apstrFrom = apstrFrom & "        ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
            apstrFrom = apstrFrom & "        AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
            apstrFrom = apstrFrom & "        AND M_SVR担当店舗.企業CD = M_店舗.企業CD "
            apstrFrom = apstrFrom & "        AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD "
            apstrFrom = apstrFrom & ") M_店舗 "
        End Select
	
		if request("chkTiku") = "on" then
			apstrFrom = apstrFrom & " inner join M_地区 on M_地区.企業CD = M_店舗.企業CD AND M_地区.地区CD = M_店舗.地区CD "
			apstrSelect = apstrSelect & ",M_地区.地区名称"
				
			apstrKoumoku = apstrKoumoku & ",地区名称"
			if apstrGroup <> "" then
				apstrGroup = apstrGroup & ",M_地区.地区名称"
			end if
		end if
		if request("chkGyo") = "on" then
			apstrFrom = apstrFrom & " inner join M_業態 on M_業態.企業CD = M_店舗.企業CD AND M_業態.業態CD = M_店舗.業態CD " 

			apstrSelect = apstrSelect & ",M_業態.業態名称"
				
			apstrKoumoku = apstrKoumoku & ",業態名称"
			if apstrGroup <> "" then
				apstrGroup = apstrGroup & ",M_業態.業態名称"
			end if
		end if
		if request("chkTenpo") = "on" then
			apstrSelect = apstrSelect & ",M_店舗.店舗名称"
			apstrKoumoku = apstrKoumoku & ",店舗名称"
			if apstrGroup <> "" then
				apstrGroup = apstrGroup & ",M_店舗.店舗名称"
			end if
		end if

		apstrFrom = apstrFrom & " on M_店舗.企業CD = " & agstrTblNm & ".企業CD " & _
					" AND M_店舗.店舗CD = " & agstrTblNm & ".店舗CD "
	end if
	
	'-- ◆コンボ区分=5の場合、仕入先略称・部門名称・企業食材名称　の取得のためテーブルをJOIN
	If (agintComType <> CLng(CON_SIIRE) Or agintComType<>cint(CHOAI_KBN)) and (agintComboKbn = 5) then
		
		'-- ◇仕入先略称
		If request("chkShiiresaki") = "on" Then
			'-- JOIN
			apstrFrom = apstrFrom & " LEFT JOIN M_企業仕入先 "
			apstrFrom = apstrFrom & "   ON H_発注F.企業CD = M_企業仕入先.企業CD "
			apstrFrom = apstrFrom & "  AND H_発注F.仕入先CD = M_企業仕入先.仕入先CD "
			
			'-- select項目
			apstrSelect = apstrSelect & ", M_企業仕入先.仕入先略称"
			
			'-- value項目
			apstrKoumoku = apstrKoumoku & ", 仕入先略称"

			'-- 集計項目
			If apstrGroup <> "" Then
				apstrGroup = apstrGroup & ", M_企業仕入先.仕入先略称"
			End If
		End If

		'-- ◇部門名称
		If request("chkBumon") = "on" Then
			'-- JOIN
			apstrFrom = apstrFrom & " LEFT JOIN M_部門 "
			apstrFrom = apstrFrom & "   ON H_発注F.企業CD = M_部門.企業CD "
			apstrFrom = apstrFrom & "  AND H_発注F.店舗CD = M_部門.店舗CD "
			apstrFrom = apstrFrom & "  AND H_発注F.部門CD = M_部門.部門CD "
			
			'-- select項目
			apstrSelect = apstrSelect & ", M_部門.部門名称"
			
			'-- value項目
			apstrKoumoku = apstrKoumoku & ", 部門名称"

			'-- 集計項目
			If apstrGroup <> "" Then
				apstrGroup = apstrGroup & ", M_部門.部門名称"
			End If
		End If

		'-- ◇企業食材名称
		If request("chkKigyoShokuzai") = "on" Then
			'-- JOIN
			apstrFrom = apstrFrom & " LEFT JOIN M_企業食材 "
			apstrFrom = apstrFrom & "   ON H_発注F.企業CD = M_企業食材.企業CD "
			apstrFrom = apstrFrom & "  AND H_発注F.企業食材CD = M_企業食材.企業食材CD "
			
			'-- select項目
			apstrSelect = apstrSelect & ", M_企業食材.企業食材名称"
			
			'-- value項目
			apstrKoumoku = apstrKoumoku & ", 企業食材名称"

			'-- 集計項目
			If apstrGroup <> "" Then
				apstrGroup = apstrGroup & ", M_企業食材.企業食材名称"
			End If
		End If

	End If

    'ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの件数取得
	xstr = "SELECT Count(*) " 
    xstr = xstr & " FROM " & agstrTblNm & " " & apstrFrom 
	xInnerJoin=""
    Select Case Right(Session("PROCID"), 1)
    Case 1
    'FCジーログイン時
		xInnerJoin = xInnerJoin & " inner join (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 "
		xInnerJoin = xInnerJoin & " on " & agstrTblNm & ".企業CD=M_店舗.企業CD AND " & agstrTblNm & ".店舗CD=M_店舗.店舗CD "
    Case 3
    'SVRログイン時
		Dim xKgyouFlg
		Dim xTenpoFlg
		Dim xTableName
		xKgyouFlg = afExistColumn(agstrTblNm,"企業CD")
		xTenpoFlg = afExistColumn(agstrTblNm,"店舗CD")
		If agstrTblNm = "M_店舗" Then
			xTableName = "M_店舗2"
		Else
			xTableName = "M_店舗"
		End If
		
	    If xKgyouFlg or xTenpoFlg Then
			xInnerJoin = xInnerJoin & " INNER JOIN (  "
			xInnerJoin = xInnerJoin & "    SELECT "
			xInnerJoin = xInnerJoin & "          *  "
			xInnerJoin = xInnerJoin & "    FROM "
			xInnerJoin = xInnerJoin & "        M_SVR担当店舗  "
			xInnerJoin = xInnerJoin & "    WHERE "
			xInnerJoin = xInnerJoin & "        ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
			xInnerJoin = xInnerJoin & "        AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
			xInnerJoin = xInnerJoin & ") " & xTableName
	    	xInnerJoin = xInnerJoin & "    ON "
	    End If
	    If xKgyouFlg Then
			xInnerJoin = xInnerJoin & agstrTblNm & ".企業CD = " & xTableName & ".企業CD  "
	    End If
	    If xTenpoFlg Then
			If xKgyouFlg Then
				xInnerJoin = xInnerJoin & "    AND " & agstrTblNm & ".店舗CD = " & xTableName & ".店舗CD  "
			else
				xInnerJoin = xInnerJoin & agstrTblNm & ".店舗CD = " & xTableName & ".店舗CD  "
			End If
	    End If
    End Select
    If Request("hidPhase")="1" or agintSyukeiFlg = 0 then
	'マスタ又は業務テーブルで集計有り
		xstr = xstr & xInnerJoin
    End If

	if agstrKeyNm <> "" then
		If Not(Right(Session("PROCID"),1) = 3 and Request("hidPhase")="1") then
			xstr = xstr & " where "
	    End If
	    If Right(Session("PROCID"),1) <> 3 Then
	    	'M_業者企業食材_店舗毎の場合
	    	if agstrKeyNm = "食材ID" then
	    		xstr = xstr & agstrTblNm & "." & agstrKeyNm & " IN (SELECT 食材ID FROM M_業者企業食材 WHERE 業者CD=" & aglngKigyoCd & ") "
	    	else
	        	xstr = xstr & agstrTblNm & "." & agstrKeyNm & " = " & aglngKigyoCd & " "
	        end if
		End If
		xstr = xstr & agstrWhere & " " & apstrGroup & " " & apstrOrder
	end if

	'データベース接続
    If cfConnectDatabase = False Then	
		Call asDisplayMsg(99)
	    exit function
    End If	

	'検索データの件数取得
	select case cfGetSearchData(xstr,apTemp,false)
	case SQL_NG
		Call csOutputLogTxt(err.number, "afMakeSQL(" & err.Description & ")" & "：" & xstr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
	    Call cfCloseDatabase
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(3)
	    Call cfCloseDatabase
		exit function
	end select

	If apTemp = 0 Then
		Call asDisplayMsg(3)
	    Call cfCloseDatabase
		Exit Function
    Else
        IF apTemp > CSV_LIMIT_COUNT Then
            Call asDisplayMsg(4)
            Call cfCloseDatabase
            Exit Function
        ELSE
            apFileLineCount = apTemp
        End If
	End If
	
	'-- DISTINCTを削除
	'--		項目「ID」以外の項目で全項目が同じﾃﾞｰﾀとなる場合があるため(PT 出庫系対応）
    xstr = "select " & apstrSelect
	xstr = xstr & " from " & agstrTblNm & " " & apstrFrom 
	If Request("hidPhase")="1" or agintSyukeiFlg = 0 then
	'マスタ又は業務テーブルで集計有り
		xstr = xstr & xInnerJoin
    End If
	if agstrKeyNm <> "" then
		If Not(Right(Session("PROCID"),1) = 3 and Request("hidPhase")="1") then
			xstr = xstr & " where "
	    End If
	    If Right(Session("PROCID"),1) <> 3 Then
	    	'M_業者企業食材_店舗毎の場合
	    	if agstrKeyNm = "食材ID" then
	    		xstr = xstr & agstrTblNm & "." & agstrKeyNm & " IN (SELECT 食材ID FROM M_業者企業食材 WHERE 業者CD=" & aglngKigyoCd & ") "
	    	else
	        	xstr = xstr & agstrTblNm & "." & agstrKeyNm & " = " & aglngKigyoCd & " "
	        end if
		End If
		xstr = xstr & agstrWhere & " " & apstrGroup & " " & apstrOrder
	end if
	apstrSQL = xstr
	agstrSessionID = session.SessionID	
	agstrKoushin = cfSetDatetime()
	'☆☆☆☆☆☆ワークにデータ格納
		
	apstrSQL = replace(apstrSQL,"'","$")
	
	xstr = "insert into WM_CSVﾀﾞｳﾝﾛｰﾄﾞ " & _
		   "(SESSIONID" & _
		   ",作成日時" & _
		   ",SQL文" & _
		   ",企業CD" & _
		   ",処理ﾌﾗｸﾞ" & _
		   ",ﾃｰﾌﾞﾙ名称" & _
		   ",選択項目) values ('" & agstrSessionID & "','" & agstrKoushin & "','" & apstrSQL & "'," & aglngKigyoCd & ",0,'" & agstrFileNm & "','" & apstrKoumoku & "')"
    
    'SQL実行
    If Not cfExecSql(xstr) Then
		Call csOutputLogTxt(err.number, "afMakeSQL(" & err.Description & ")" & "：" & xstr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
	    Call cfCloseDatabase
        Exit Function
    End If

	'データベース接続解除
	call cfCloseDatabase

	afMakeSQL = true
	
end function

function afMakeWhere()
'************************************************************************
'*  関数名　　: afMakeWhere 
'*  版数　　　: 001
'*  機能概要　: Where文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/24 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*  更新履歴  : 2011/03/29 Rev 11.3.29 発注テーブル対応 by 宮本
'*  更新履歴  : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*            : Rev 16.2.22  No.15_087 ＣＳＶＤＬのＤＬ項目追加 by 高木
'*            : Rev 24.1.17 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 山下
'************************************************************************
Dim EigyoCD
	afMakeWhere = false
	
	if agSearchKey = "" then
		agstrWhere = null
	else
	    If Right(Session("PROCID"),1) <> 3 Then
	        agstrWhere = " AND "
		End If
		if agSearchKey = "企業反映日付" then
			agstrWhere = agstrWhere & agSearchKey & " BETWEEN '" & Request("hidDayFrom") & " 00:00:00' AND '" & Request("hidDayTo") & " 99:99:99' "
		else
			agstrWhere = agstrWhere & agSearchKey & " BETWEEN '" & Request("hidDayFrom") & "' AND '" & Request("hidDayTo") & "' "
		end if
	    If Right(Session("PROCID"),1) = 3 And agintComboKbn <> 0 Then
	    'SVRログイン時
	        '店舗CSV取得
	        Dim xTenpoCSV
		    If Not cfGetTenpoCSV(Session("wk_ComCD"), Session("LogonId"), 0, Right(Session("PROCID"),1), xTenpoCSV, True, True, "", True) Then
		    	Call csOutputLogTxt(err.number, "afMakeWhere:店舗CSV取得ｴﾗｰ(" & err.Description & ")", "Error", Session("PROCID"))
	        	call asDisplayMsg(99)
		    	Exit Function
		    End If
	        agstrWhere = agstrWhere & " AND RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8) + RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4) IN (" & xTenpoCSV & ")"
		End If
	end if

	
	if cint(agSearchKey2)=0 or cint(agSearchKey2)=1 then
		if Request("selKigyo")<>"NOSELECT" and Request("selKigyo")<>"" then 
			if agintComType=cint(CON_SIIRE) Or agintComType=cint(CHOAI_KBN) then
			'M_業者企業食材_店舗毎の場合
		    	if agstrKeyNm = "食材ID" then
		    		agstrWhere = agstrWhere & " AND " & agstrTblNm & "." & agstrKeyNm & " IN (SELECT 食材ID FROM M_業者企業食材 WHERE 企業CD=" & Request("selKigyo") & ")"
		    	else
					agstrWhere = agstrWhere & " AND " & agstrTblNm & ".企業CD = " & Request("selKigyo")
				end if
			else
				agstrWhere = agstrWhere & " AND " & agstrTblNm & ".仕入先CD = " & Request("selKigyo")
			end if
		end if
	else
		if Request("selKigyo")<>"NOSELECT" and Request("selKigyo")<>"" then 
			if agintComType=cint(CON_SIIRE) Or agintComType=cint(CHOAI_KBN) then
				if agstrTblNm = "VS_売上伝票" Or agstrTblNm = "VS_売上伝票_軽減税率" Or agstrTblNm = "VS_売上伝票_ﾄｰﾎｰ発注" then
					agstrWhere = agstrWhere & " AND " & agstrTblNm & ".仕入先営業所CD = " & Request("selKigyo")
				else
					agstrWhere = agstrWhere & " AND " & agstrTblNm & ".営業所CD = " & Request("selKigyo")
				end if
			end if
		end if
	end if
	
	'曜日選択　’Rev 11.12.08
	If agintYobikbn = 1 Then
		Dim xYobiChecked
		Dim xIdx
			
		For xIdx = 1 To 7
			If Request("chkYobi" & xIdx) = "1" then
				If xYobiChecked = "" Then
					xYobiChecked = xIdx
				Else
					xYobiChecked = xYobiChecked & "," & xIdx
				End If
			End If		
		Next
		
		If xYobiChecked <> "" Then
			agstrWhere = agstrWhere & " AND 曜日区分 in (" & xYobiChecked & ")"
		End If	
		
	End If
	
	
	if agintSyukeiFlg = 0 then
'' add-sta 2007/08/28
		If CInt(Session("Wk_ComType")) = 4 Then
			' 店舗ユーザ時は集計でも自店舗CDを絞込条件にする
			agstrWhere = agstrWhere & " and " & agstrTblNm & ".店舗CD = " & aglngTenpoCd & " "
		End If
'' add-end 2007/08/28
		afMakeWhere = true
		exit function
	end if		
	
	if agintComType<>cint(CON_SIIRE) AND agintComType<>cint(CHOAI_KBN) then
	'仕入先ログイン以外
		select case agintComboKbn
		case 1, 5
		'地区・業態・店舗
			if request("rdoSettei") = 0 then
			'地区
				if Request("selTiku")<>"NOSELECT" and Request("selTiku")<>"" then
					if afGetTikuGyotai() = false then exit function
					agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD IN (" & agstrTenpoData & ")"
				else
					if Request("selTenpo")<>"NOSELECT" and Request("selTenpo")<>"" then 
						agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD = " & Request("selTenpo")
					end if
				end if
			else
			'業態or店舗
				if Request("selGyotai")<>"NOSELECT" and Request("selGyotai")<>"" then 
					if afGetTikuGyotai() = false then exit function
					agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD IN (" & agstrTenpoData & ")"
				else
					if Request("selTenpo")<>"NOSELECT" and Request("selTenpo")<>"" then 
						agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD = " & Request("selTenpo")
					end if
				end if
			end if
		case 2
		'店舗・部門・科目
			if Request("selTenpo")<>"NOSELECT" and Request("selTenpo")<>"" then 
				agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD = " & Request("selTenpo")
			end if
			if Request("selBumon")<>"NOSELECT" and Request("selBumon")<>"" then 
				agstrWhere = agstrWhere & " AND " & agstrTblNm & ".部門CD = " & Request("selBumon")
			end if
			if Request("selKamoku")<>"NOSELECT" and Request("selKamoku")<>"" then 
				agstrWhere = agstrWhere & " AND " & agstrTblNm & ".科目CD = " & Request("selKamoku")
			end if
		case 3
		'地区・業態・店舗・部門・科目
			if request("rdoSettei") = 0 then
			'地区
				if Request("selTiku")<>"NOSELECT" and Request("selTiku")<>"" then 
					if afGetTikuGyotai() = false then exit function
					agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD IN (" & agstrTenpoData & ")"
				else
					if Request("selTenpo")<>"NOSELECT" and Request("selTenpo")<>"" then 
						agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD = " & Request("selTenpo")
					end if
				end if
			else
			'業態or店舗
				if Request("selGyotai")<>"NOSELECT" and Request("selGyotai")<>"" then 
					if afGetTikuGyotai() = false then exit function
					agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD IN (" & agstrTenpoData & ")"
				else
					if Request("selTenpo")<>"NOSELECT" and Request("selTenpo")<>"" then 
						agstrWhere = agstrWhere & " AND " & agstrTblNm & ".店舗CD = " & Request("selTenpo")
					end if
				end if
			end if
			if Request("selBumon")<>"NOSELECT" and Request("selBumon")<>"" then 
				agstrWhere = agstrWhere & " AND " & agstrTblNm & ".部門CD = " & Request("selBumon")
			end if
			if Request("selKamoku")<>"NOSELECT" and Request("selKamoku")<>"" then 
				agstrWhere = agstrWhere & " AND " & agstrTblNm & ".科目CD = " & Request("selKamoku")
			end if
		end select
	end if
	
	'企業本部ﾛｸﾞｲﾝ時で発注選択時
	if Right(Session("PROCID"),1) = 0 and cint(Session("Wk_ComType"))=cint(CON_HONBU) and agintHacchukbn = 1 then
		if Request("selHacchu") <> "NOSELECT" Then
			' 発注時、配送部門で絞り込む
			agstrWhere = agstrWhere & " AND " & agstrTblNm & ".本部配送部門CD = " & Request("selHacchu")
		End If
	end if


	afMakeWhere = true
	
end function

function afGetTikuGyotai()
'************************************************************************
'*  関数名　　: afGetTikuGyotai 
'*  版数　　　: 001
'*  機能概要　: 対象店舗CD取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2010/05/10 Rev 10.5.10 ログ出力処理追加 by 田坂
'************************************************************************
Dim apintindex
Dim apstrTable
Dim apintCD
Dim aplngCnt
Dim apstrTemp()
Dim xTemp

	afGetTikuGyotai = false
	
	if request("rdoSettei") = 0 then
		xTemp = 15
		apstrTable = "地区"
		apintCD = Request("selTiku")
	else
		xTemp = 16
		apstrTable = "業態"
		apintCD = Request("selGyotai")
	end if

	xStr = "select 店舗CD from M_" & apstrTable & " " & _
		   "inner join M_店舗 on M_" & apstrTable & ".企業CD = M_店舗.企業CD " & _
		   "AND M_" & apstrTable & "." & apstrTable & "CD = M_店舗." & apstrTable & "CD " & _
		   "where M_" & apstrTable & ".企業CD = " & aglngKigyoCD & " AND M_" & apstrTable & "." & apstrTable & "CD = " & apintCD  
	
	if Request("selTenpo") <> "NOSELECT" and Request("selTenpo") <> "" then
		xStr = xStr & " AND M_店舗.店舗CD = " & Request("selTenpo")
	end if
	if agFcSeeKigyoCd<>"" then
	'FCジーログイン時
		xStr = xStr & " AND M_店舗.FCｵｰﾅｰ企業CD = " & agFcSeeKigyoCd
	end if
	
	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngCnt,apstrTemp,true)
	case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTikuGyotai(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		if Request("selTenpo") <> "NOSELECT" and Request("selTenpo") <> "" then
			call asDisplayMsg(xTemp + 2)
			exit function
		else
			call asDisplayMsg(xTemp)
			exit function
		end if
	end select
	
	for apintindex = 0 to ubound(apstrTemp,2)
		if apintindex = 0 then
			agstrTenpoData = cstr(apstrTemp(0,0))
		else
			agstrTenpoData = agstrTenpoData & "," & cstr(apstrTemp(0,apintindex))
		end if
	next
	
	afGetTikuGyotai = true
	
end function

function afExeKick()
'************************************************************************
'*  関数名　　: afExeKick 
'*  版数　　　: 001
'*  機能概要　: Exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/13 Ver 001 版数を001とする  by 宮城
'*            : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'************************************************************************
Dim wshShell		'オブジェクト
Dim apstrCommand	

	afExeKick = false
	
	apstrCommand = right("00000000000000000000" & session.SessionID,20)                 'セッションID
	apstrCommand = apstrCommand & agstrKoushin                                          '更新日付
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmf510.exe " & apstrCommand & ASPIT_TYPE		
	Set wshShell=Nothing
	
	afExeKick = true
	
end function
%>
<%
sub asLoopHTML()
'************************************************************************
'*  関数名　　: afMakeSQL 
'*  版数　　　: 001
'*  機能概要　: 選択フィールド名称を取得しSQL文を作成する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/13 Ver 001 版数を001とする  by 宮城
'*            : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim apstrMenuYMD
Dim apstrForeColorM
Dim apstrBackColorM
Dim apstrMeta
Dim apintCnt
	
	apintCnt = request("hidCnt")
	if apintCnt = "" then apintCnt = -1
	
	apstrMeta = "<META HTTP-EQUIV=Refresh CONTENT=10;URL=meisai.asp?hidDownLoad=2&hidFileNm=" & agstrFileNm & _
                "&hidTblNm=" & agstrTblNm & "&hidSessionID=" & agstrSessionID & "&hidsakusei=" & left(agstrKoushin,10) & right(agstrKoushin,8) & "&hidPrivateInfoFlg=" & apPrivateInfoFlg & _
                "&hidOfficialName=" & apOfficialName & "&hidFileLineCount=" & apFileLineCount & "&hidstrFileNm=" & agstrFileNm & ";>"
	apstrMenuYMD = "<b><marquee>＜只今、対象データの圧縮ファイルを作成中です。しばらくお待ち下さい。＞</marquee></b>"
	apstrForeColorM = "#ff6600"
	apstrBackColorM = "Snow"
	
%>	<body onload="frmCommand.submit()"><%=apstrMeta%>
		<form action="meisai.asp" method="POST" name="frmDownLoad" target="fraMeisai" onsubmit="return false">
			<table align="center" height=90% width=100%><tr><td>
			<table WIDTH=60% ALIGN="center" height="40px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			bordercolordark=<%cwStr(MASTER_TABLE_BORDERCOLORDARK) %> bordercolorlight=<%cwStr(MASTER_TABLE_BORDERCOLORLIGHT) %>>
				<tr>
					<td nowrap bgcolor="<%cwStr(apstrBackColorM) %>">
						<font color="<%=apstrForeColorM%>"><%=apstrMenuYMD%></font>
					</td>
				</tr>
			</table>
			</td>
			</tr>
			</table>
			<input type="hidden" name="hidSessionID"      value="<%cwStr(agstrSessionID)%>">
			<input type="hidden" name="hidsakusei"        value="<%cwStr(agstrKoushin)%>">
			<input type="hidden" name="hidTblNM"          value="<%cwStr(agstrTblNm)%>">
			<input type="hidden" name="hidFileNm"         value="<%cwStr(agstrFileNm)%>">
			<input type="hidden" name="hidCnt"            value="<%cwStr(apintCnt + 1)%>">
			<input type="hidden" name="hidPrivateInfoFlg" value="<%cwStr(apPrivateInfoFlg)%>">
			<input type="hidden" name="hidOfficialName"   value="<%cwStr(apOfficialName)%>">
			<input type="hidden" name="hidFileLineCount"  value="<%cwStr(apFileLineCount)%>">
			<input type="hidden" name="hidstrFileNm"      value="<%cwStr(agstrFileNm)%>">
		</form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidCommandPhase" value="2">
		</form>
	</body>
<%
end sub
%>
<%
sub asBreakHTML()
'************************************************************************
'*  関数名　　: asBreakHTML 
'*  版数　　　: 001
'*  機能概要　: CABファイル作成処理終了時HTML
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
    'ﾀﾞｳﾝﾛｰﾄﾞ

%>	
	<body onload="frmCommand.submit();frmDownLoad.submit();">
		<form action="meisai.asp" method="POST" name="frmDownLoad" target="fraMeisai" onsubmit="return false">
		<table align="center" height=90% valign="middle">
		<tr>
		<td align="center">
			<strong><font color="red">圧縮ファイルの作成が正常に終了しました。</font></strong>
		</td>
		</tr>
		</table>
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidsakusei" value="<%=agstrKoushin%>">
		<input type="hidden" name="hidTblNM" value="<%=agstrTblNm%>">
		<input type="hidden" name="hidField" value="<%=request("hidField")%>">
		<input type="hidden" name="hidFileNm" value="<%=agstrFileNm%>">
		<input type="hidden" name="hidDownLoad" value="3">
		</form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidCommandPhase" value="2">
		</form>
	</body>
	
<%
end sub
%>
<%
function afChkFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  版数　　　: 001
'*  機能概要　: exe処理が終了したかどうか確認する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/13 Ver 001 版数を001とする  by 宮城
'*  更新履歴  : 2010/05/10 Rev 10.5.10 ログ出力処理追加 by 田坂
'*            : Rev 20.1.14  No.34 店舗価格、本部価格の表示の改修（s-1014） by 川村
'************************************************************************
Dim apstrTemp()
Dim aplngCnt

	afChkFile = false
	
	xstr = "select 処理ﾌﾗｸﾞ from WM_CSVﾀﾞｳﾝﾛｰﾄﾞ where SESSIONID = '" & agstrSessionID & "' and 作成日時 = '" & left(agstrKoushin,10) & " " & right(agstrKoushin,8) & "'"
	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngCnt,apstrTemp,true)
	case SQL_NG
		Call csOutputLogTxt(err.number, "afChkFile(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(10)
		exit function
	end select
	if apstrTemp(0,0) <> "" then
		agChkExe = cint(apstrTemp(0,0))
	else
		agChkExe = 0
	end if
	
	afChkFile = true
	
end function
%>
<%
function afCSVDL()
'************************************************************************
'*  関数名　　: afCSVDL 
'*  版数　　　: 001
'*  機能概要　: CABファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/14 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2004/10/07 Ver 002 フォルダの変更  by 山村
'*  更新履歴  : 2010/05/10 Rev 10.5.10 開発中のみ～のコメント追加 by 田坂
'************************************************************************
dim apstrKoushin

	apstrKoushin = left(agstrKoushin,4) & mid(agstrKoushin,6,2) & mid(agstrKoushin,9,2) & mid(agstrKoushin,11,2) & mid(agstrKoushin,14,2) & mid(agstrKoushin,17,2) 
	ReadDirectory = "c:\tempcab\" & ccur(Session.SessionID) & apstrKoushin & "\"
'	ReadDirectory = "c:\tempcab\" & apstrKoushin & "\"
'	FileNm = agstrTblNm & ".cab"
	FileNm = agstrFileNm & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		afCSVDL = false
		exit function
	end if
	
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
'	Response.Clear 'デバッグ環境ではResponse.Flushのの後のResponse.Clearは許可されない。  開発中のみコメント化
'	Response.Buffer = false '開発中のみコメント化
	
	afCSVDL = true
	
end function
%>
<%
function afExtFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  機能概要　: CABファイルの存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrKoushin

	afExtFile = false 
	
	apstrKoushin = left(agstrKoushin,4) & mid(agstrKoushin,6,2) & mid(agstrKoushin,9,2) & mid(agstrKoushin,11,2) & mid(agstrKoushin,14,2) & mid(agstrKoushin,17,2) 
	ReadDirectory = "c:\tempcab\" & ccur(Session.SessionID) & apstrKoushin & "\"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & agstrFileNm & ".cab") then
'	if not FSO.FileExists(ReadDirectory & agstrTblNm & ".cab") then
		exit function
	end if
	
	afExtFile = true 
end function 
%>
<%
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML 
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/21 Ver 001 版数を001とする  by 山村
'*            : 2002/05/24 Ver 002 DL条件のコンボボックス追加  by みやぎ
'*            : 2006/02/06 Ver 003 勤怠集計DL対応  by toho大森
'*            : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*            : 2011/03/29 Rev 11.3.29 発注テーブル対応 by 宮本
'*            : 2011/04/22 Rev 11.3.29 SVRﾛｸﾞｲﾝ時は配送部門非表示 by 西野
'*            : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*            : Rev 16.2.22  No.15_087 ＣＳＶＤＬのＤＬ項目追加 by 高木
'*            : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*            : Rev 19.3.7  仕入先ログイン時、 「全選択」「全選択解除」ボタンを表示 by 末永
'*            : Rev 24.1.17 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 山下
'************************************************************************
Dim apintIdx
Dim apintIdx2
Dim apintIdx3
Dim apstrColor
Dim apintCnt
Dim apintCnt2
Dim apstrKigyo()
Dim apstrHacchu()
Dim apselKigyoNm
Dim xTemp
Dim apintTaisyo
Dim apstrChecked
Dim apstrValue
Dim apTenpo
Dim apintSyukeiFlg

	xTemp = 0
	apintTaisyo	= replace(request("hidSyukeiTaisyo")," ","")
	agstrTaisyo  = split(cstr(apintTaisyo),",",-1,1)
	if apintTaisyo = "0" then
		redim preserve agstrTaisyo(0)
	end if
		
	if agintComType=cint(CON_SIIRE) then
	'仕入先ログイン時
		if cint(agSearchKey2)=0 or cint(agSearchKey2)=1 then
			xTemp=11
			apselKigyoNm = "企業"
			xStr = "SELECT M_企業選択.企業CD,M_企業.企業略称 " & _
				   "FROM M_企業 INNER JOIN M_企業選択 ON M_企業.企業CD=M_企業選択.企業CD " & _
				   "WHERE M_企業選択.仕入先CD = " & aglngKigyoCd & " " & _
				   "ORDER BY M_企業選択.企業CD"
		else
			xTemp=13
			apselKigyoNm = "営業所"
			xStr = "SELECT 営業所CD,営業所名称 " & _
				   "FROM M_仕入先営業所 " & _
				   "WHERE 仕入先CD = " & aglngKigyoCd & " " & _
				   " UNION " & _
				   " select 0 as 営業所CD,'営業所設定なし' as 営業所名称 " & _
				   "ORDER BY 営業所CD"
		end if
    elseif agintComType=cint(CHOAI_KBN) then
    '帳合仕入先ログイン時
        if cint(agSearchKey2)=0 or cint(agSearchKey2)=1 then
			xTemp=11
			apselKigyoNm = "企業"
			xStr = "SELECT M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD,M_企業.企業略称 " & _
				   "FROM M_企業 " & _
				   "INNER JOIN M_ﾄｰﾎｰ取引帳合先店舗関連 ON M_企業.企業CD=M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD " & _
				   "WHERE M_ﾄｰﾎｰ取引帳合先店舗関連.帳合仕入先CD = " & aglngKigyoCd & " " & _
				   "GROUP BY M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD,M_企業.企業略称 " & _
				   "ORDER BY M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD"
		else
			xTemp=13
			apselKigyoNm = "営業所"
			xStr = "SELECT 営業所CD,営業所名称 " & _
				   "FROM M_仕入先営業所 " & _
				   "INNER JOIN M_ﾄｰﾎｰ取引帳合先店舗関連 ON M_仕入先営業所.仕入先CD=M_ﾄｰﾎｰ取引帳合先店舗関連.帳合仕入先CD " & _
				   "WHERE M_ﾄｰﾎｰ取引帳合先店舗関連.帳合仕入先CD = " & aglngKigyoCd & " " & _
				   " UNION " & _
				   " select 0 as 営業所CD,'営業所設定なし' as 営業所名称 " & _
				   "ORDER BY 営業所CD"
		end if
	else
	'仕入先・帳合仕入先以外ログイン時
		select case agintComboKbn
		case 0
		'M_ﾃｰﾌﾞﾙ管理.コンボ区分=0の場合
			if cint(agSearchKey2)=0 or cint(agSearchKey2)=1 then
			'M_ﾃｰﾌﾞﾙ管理.検索KEY=0,1の場合
				if Request("hidPhase")<>"1" then
				'業務テーブル選択時
					xTemp=11
					apselKigyoNm = "仕入先"

					'店舗ユーザはマスタDL不可とする－Ver 4.6.22
					if cint(Session("Wk_ComType"))=cint(CON_TENPO) then
					'店舗起動時
						xStr = "select DISTINCT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 From M_企業仕入先" & _
							   " inner join M_店舗仕入先選択 " & _
							   " on M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD" & _
							   " and M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD" & _
							   " where M_企業仕入先.企業CD = " & aglngKigyoCd & _
							   " and M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & _
							   " order by M_企業仕入先.仕入先CD"
					elseif Right(Session("PROCID"),1) = 0 then
					'本部起動時
						xStr = "select DISTINCT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 From M_企業仕入先" & _
							   " where M_企業仕入先.企業CD = " & aglngKigyoCd & _
							   " order by M_企業仕入先.仕入先CD"
					elseif Right(Session("PROCID"),1) = 1 then
					'FCジー起動時
						xStr = "select DISTINCT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 From M_企業仕入先" & _
							   " inner join M_店舗仕入先選択 " & _
							   " on M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD" & _
							   " and M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD" & _
							   " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 " & _
							   " ON M_店舗仕入先選択.企業CD=M_店舗.企業CD AND M_店舗仕入先選択.店舗CD=M_店舗.店舗CD" & _
							   " where M_企業仕入先.企業CD = " & aglngKigyoCd & _
							   " order by M_企業仕入先.仕入先CD"
					elseif Right(Session("PROCID"),1) = 3 then
					'SVR起動時
	                    xStr =""
	                    xStr = xStr & "SELECT DISTINCT "
	                    xStr = xStr & "      M_企業仕入先.仕入先CD "
	                    xStr = xStr & "    , M_企業仕入先.仕入先略称  "
	                    xStr = xStr & "FROM "
	                    xStr = xStr & "    M_企業仕入先  "
	                    xStr = xStr & "    INNER JOIN M_店舗仕入先選択  "
	                    xStr = xStr & "        ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD  "
	                    xStr = xStr & "        AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD  "
	                    xStr = xStr & "    INNER JOIN (  "
	                    xStr = xStr & "        SELECT "
	                    xStr = xStr & "              M_SVR担当店舗.企業CD "
	                    xStr = xStr & "             ,M_SVR担当店舗.店舗CD "
	                    xStr = xStr & "        FROM "
	                    xStr = xStr & "            M_SVR担当店舗  "
	                    xStr = xStr & "        WHERE "
	                    xStr = xStr & "            ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
	                    xStr = xStr & "            AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
	                    xStr = xStr & "    ) M_SVR担当店舗  "
	                    xStr = xStr & "        ON M_店舗仕入先選択.企業CD = M_SVR担当店舗.企業CD  "
	                    xStr = xStr & "        AND M_店舗仕入先選択.店舗CD = M_SVR担当店舗.店舗CD  "
	                    xStr = xStr & "ORDER BY "
	                    xStr = xStr & "    M_企業仕入先.仕入先CD "
					end if
				end if
			else
			'M_ﾃｰﾌﾞﾙ管理.検索KEY=0,1以外の場合
				if Request("hidPhase")<>"1" then	
				'業務テーブル選択時
					xTemp=14
					apselKigyoNm = "店舗"
					xStr = "select 店舗CD,店舗名称 From M_店舗" & _
						   " where 企業CD = " & aglngKigyoCd 
					if agFcSeeKigyoCd<>"" then
						xStr = xStr & " and FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd
					end if
							
					xStr = xStr & " order by 店舗CD"
				end if
			end if
		case else
		'M_ﾃｰﾌﾞﾙ管理.コンボ区分=0以外の場合
			'表示コンボ作成
			if afGetCombo(agintComboKbn) = false then
				exit sub
			end if
			if Request("hidPhase")<>"1" then
				'業務テーブル選択時
				if cint(agSearchKey2)=0 or cint(agSearchKey2)=1 then
					xTemp=11
					apselKigyoNm = "仕入先"

					'店舗ユーザはマスタDL不可とする－Ver 4.6.22
					if cint(Session("Wk_ComType"))=cint(CON_TENPO) then
					'店舗起動時
						xStr = "select DISTINCT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 From M_企業仕入先" & _
							   " inner join M_店舗仕入先選択 " & _
							   " on M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD" & _
							   " and M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD" & _
							   " where M_企業仕入先.企業CD = " & aglngKigyoCd & _
							   " and M_店舗仕入先選択.店舗CD = " & aglngTenpoCd & _
							   " order by M_企業仕入先.仕入先CD"
					elseif Right(Session("PROCID"),1) = 0 then
					'本部起動時
						xStr = "select DISTINCT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 From M_企業仕入先" & _
							   " where M_企業仕入先.企業CD = " & aglngKigyoCd & _
							   " order by M_企業仕入先.仕入先CD"
					elseif Right(Session("PROCID"),1) = 1 then
					'FCジー起動時
						xStr = "select DISTINCT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 From M_企業仕入先" & _
							   " inner join M_店舗仕入先選択 " & _
							   " on M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD" & _
							   " and M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD" & _
							   " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 " & _
							   " ON M_店舗仕入先選択.企業CD=M_店舗.企業CD AND M_店舗仕入先選択.店舗CD=M_店舗.店舗CD" & _
							   " where M_企業仕入先.企業CD = " & aglngKigyoCd & _
							   " order by M_企業仕入先.仕入先CD"
					elseif Right(Session("PROCID"),1) = 3 then
					'SVR起動時
	                    xStr =""
	                    xStr = xStr & "SELECT DISTINCT "
	                    xStr = xStr & "      M_企業仕入先.仕入先CD "
	                    xStr = xStr & "    , M_企業仕入先.仕入先略称  "
	                    xStr = xStr & "FROM "
	                    xStr = xStr & "    M_企業仕入先  "
	                    xStr = xStr & "    INNER JOIN M_店舗仕入先選択  "
	                    xStr = xStr & "        ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD  "
	                    xStr = xStr & "        AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD  "
	                    xStr = xStr & "    INNER JOIN (  "
	                    xStr = xStr & "        SELECT "
	                    xStr = xStr & "              M_SVR担当店舗.企業CD "
	                    xStr = xStr & "             ,M_SVR担当店舗.店舗CD "
	                    xStr = xStr & "        FROM "
	                    xStr = xStr & "            M_SVR担当店舗  "
	                    xStr = xStr & "        WHERE "
	                    xStr = xStr & "            ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
	                    xStr = xStr & "            AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
	                    xStr = xStr & "    ) M_SVR担当店舗  "
	                    xStr = xStr & "        ON M_店舗仕入先選択.企業CD = M_SVR担当店舗.企業CD  "
	                    xStr = xStr & "        AND M_店舗仕入先選択.店舗CD = M_SVR担当店舗.店舗CD  "
	                    xStr = xStr & "ORDER BY "
	                    xStr = xStr & "    M_企業仕入先.仕入先CD "
					end if
				end if
			end if
			if agintComboKbn <> 2 then
				call asMakeListHtml()
			end if
		end select
	end if
	if xTemp <> 0 then
		select case cfMkArraySearchData(xStr,apintCnt,apstrKigyo,true)
		case SQL_NG
		'エラー
		    Call csOutputLogTxt(err.number, "asEditHTML(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
			call asDisplayMsg(99)
			exit sub
		case SQL_DATA_NONE
		'検索データ無し
			if agintComType=cint(CON_SIIRE) then
				call asDisplayMsg(12)
			else
				call asDisplayMsg(xTemp)
			end if
			exit sub
		end select
	end if

 	xTemp = 0

   '発注区分取得
	if agintHacchukbn = 1 then
		xTemp=11
		if Right(Session("PROCID"),1) = 0 and cint(Session("Wk_ComType"))=cint(CON_HONBU) then
		'企業本部起動時
			xStr = "select DISTINCT M_店舗.店舗CD,M_店舗.店舗名称 From M_店舗" & _
				   "  LEFT JOIN" & _
				   "       M_店舗詳細" & _
				   "    ON M_店舗.企業CD = M_店舗詳細.企業CD" & _
				   "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD" & _
				   "  LEFT JOIN" & _
				   "       M_企業修正" & _
				   "    ON M_店舗.企業CD = M_企業修正.企業CD" & _
				   " where M_店舗.企業CD = " & aglngKigyoCd & _
				   "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'" & _
				   "   THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)" & _
				   "   ELSE '9999/99/99' END) >= '" & left(cfSetDatetime(),10) & "'" & _
				   "   AND M_店舗.店舗区分 = 2" & _
				   " ORDER BY M_店舗.店舗CD"
		end if
	end if
	
	if xTemp <> 0 then
		select case cfMkArraySearchData(xStr,apintCnt2,apstrHacchu,true)
		case SQL_NG
		'エラー
		    Call csOutputLogTxt(err.number, "asEditHTML(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
			call asDisplayMsg(99)
			exit sub
		case SQL_DATA_NONE
		'検索データ無し
			if agintComType=cint(CON_SIIRE) then
				call asDisplayMsg(19)
				exit sub
			elseif agintHacchukbn = 1 then
			else
				call asDisplayMsg(xTemp)
				exit sub
			end if
		end select
	end if
	
	
	if Request("hidPhase")="2" then		
		'店舗ユーザはマスタDL不可とする－Ver 4.6.22
		if cint(Session("Wk_ComType"))=cint(CON_TENPO) then
			if agintComboKbn = 2 or agintComboKbn = 3 then %>
			<body onload="frmCommand.submit();asSetDate();
<% '' add-sta 2007/08/28 %>
<%	If Request("rdoSyukei") = 1 Then %>
<%		' 集計なしの場合のみ %>
<% '' add-end 2007/08/28 %>
						  csChgSecondListValue(frmDownLoad.selBumon,frmDownLoad.selTenpo.selectedIndex,
						  null,false,true,valSecond,txtSecond,cntSecond);
<% '' add-sta 2007/08/28 %>
<%	End If %>
<% '' add-end 2007/08/28 %>
				">
<%			else %>
				<body onload="frmCommand.submit();asSetDate();">
<%			end if %>
<%		else %>
			<body onload="frmCommand.submit();asSetDate();">
<%		end if %>

		<form action="meisai.asp" method="POST" name="frmDownLoad" target="fraMeisai" onsubmit="return false">
		<!--ダウンロード-->
		<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td width="110px" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white"><%=agSearchKey%></font></td>
			<td width="" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%
		call asSetDate("hidDayFrom")
%>
				～<input type="hidden" name="hidDayFrom"><br>
<%
		call asSetDate("hidDayTo")
%>
				<input type="hidden" name="hidDayTo"></td></tr>
<%
		if (cint(agSearchKey2)=0 or cint(agSearchKey2)=1 or agintComType=cint(CON_SIIRE) or agintComType=cint(CHOAI_KBN)) and request("rdoSyukei") <> 0 then
%>
			<tr>
				<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white"><%=apselKigyoNm%></font></td>
				<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size=1 name="selKigyo" style="width:100%">
<%
			  	call csMakeList(apstrKigyo,0,1,request("selKigyo"),true,apintCnt)
%>
				</select></td></tr>
<%
		else
%>
			<input type="hidden" name="selKigyo" value="<%=request("selKigyo")%>">
			
<%		
		end if
		
		%>
<%
		if Right(Session("PROCID"),1) = 0 and cint(Session("Wk_ComType"))=cint(CON_HONBU) and cint(agintHacchukbn)=1 then
%>      <!--企業本部ﾛｸﾞｲﾝ時で、発注区分=1の場合 配送部門表示-->
			<tr>
				<td align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">配送部門</font></td>
				<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size=1 name="selHacchu" style="width:100%">
<%
			  	call csMakeList(apstrHacchu,0,1,request("selHacchu"),true,apintCnt2)
%>
				</select></td></tr>
<%
		else
%>
			<input type="hidden" name="selHacchu" value="<%=request("selHacchu")%>">
			
<%		
		end if
		
		%></table>
		<script language="javascript">
		<!--
    <%if request("hidListSub") = 1 then%>
        document.frmDownLoad.selYear[0].value="<%=left(request("hidDayFrom"),4)%>"
    document.frmDownLoad.selMonth[0].value="<%=mid(request("hidDayFrom"),6,2)%>"
    document.frmDownLoad.selYear[1].value="<%=left(request("hidDayTo"),4)%>"
    document.frmDownLoad.selMonth[1].value="<%=mid(request("hidDayTo"),6,2)%>"
    <%if cint(agGetuKbn)=0 then%>
        document.frmDownLoad.selDay[0].value="<%=right(request("hidDayFrom"),2)%>"
    document.frmDownLoad.selDay[1].value="<%=right(request("hidDayTo"),2)%>"
<%end if%>
asSetDate();
    <%end if%>
-->
		</script>
	<%
	else
		'店舗ユーザはマスタDL不可とする－Ver 4.6.22
		if cint(Session("Wk_ComType"))=cint(CON_TENPO) then
			if agintComboKbn = 2 or agintComboKbn = 3 then %>
			<body onload="frmCommand.submit();
						  csChgSecondListValue(frmDownLoad.selBumon,frmDownLoad.selTenpo.selectedIndex,
						  null,false,true,valSecond,txtSecond,cntSecond);">
<%			else %>
				<body onload="frmCommand.submit();">
<%			end if %>
<%		else %>
			<body onload="frmCommand.submit();">
<%		end if %>

		<form action="meisai.asp" method="POST" name="frmDownLoad" target="fraMeisai" onsubmit="return false">
<%
	end if
	
	if agintComType<>cint(CON_SIIRE) AND agintComType<>cint(CHOAI_KBN) then
		if request("rdoSyukei") = 1 then
%>	
		<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
<%
		select case agintComboKbn
		case 1, 5
%>
			<tr>
			<td align="left" width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">条件設定</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%			'店舗ユーザはマスタDL不可とする－Ver 4.6.22
			if cint(Session("Wk_ComType"))=cint(CON_TENPO) then %>
				<input type="radio" value="2" onclick="sfList(2);" name="rdoSettei" checked>店舗
<%			else %>
				<%select case request("rdoSettei")
				case 0%>
				<input type="radio" value="0" onclick="sfList(0);" name="rdoSettei" checked>地区
				<input type="radio" value="1" onclick="sfList(1);" name="rdoSettei">業態
				<input type="radio" value="2" onclick="sfList(2);" name="rdoSettei">店舗
				<%case 1%>
				<input type="radio" value="0" onclick="sfList(0);" name="rdoSettei" >地区
				<input type="radio" value="1" onclick="sfList(1);" name="rdoSettei" checked>業態
				<input type="radio" value="2" onclick="sfList(2);" name="rdoSettei">店舗
				<%case 2%>
				<input type="radio" value="0" onclick="sfList(0);" name="rdoSettei" >地区
				<input type="radio" value="1" onclick="sfList(1);" name="rdoSettei">業態
				<input type="radio" value="2" onclick="sfList(2);" name="rdoSettei" checked>店舗
				<%end select%>
<%			end if %>
			</td>
			</tr>
			<tr>
			<td align="left" width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white"><label id="labOya">地区</label></font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="Oya">
			</div>
			<font id="Ko"></font>
			</td></tr>
		<!--	<tr>
			<td align="left" width="107px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">店舗名称</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size=1 name="selTenpo" style="width:100%">
<%
			'call csMakeList(agstrSecond,0,1,request("selTenpo"),true,ubound(agstrSecond,2))
%>
			</select>
			</td></tr>-->
			<script language="javascript">
			<!--
    <%				'店舗ユーザはマスタDL不可とする－Ver 4.6.22
    if cint(Session("Wk_ComType"))=cint(CON_TENPO) then %>
        sfList(2);
    document.frmDownLoad.selTenpo.value="<%=aglngTenpoCd%>"
<%				else %>
    sfList(<%=request("rdoSettei")%>);
    <%select case request("rdoSettei")
					case 0%>
						document.frmDownLoad.selTiku.value="<%=request("selTiku")%>"
					<%case 1%>
						document.frmDownLoad.selGyotai.value="<%=request("selGyotai")%>"
					<%case 2%>
						document.frmDownLoad.selTenpo.value="<%=request("selTenpo")%>"
					<%end select%>
<%				end if %>
			-->
			</script>
<%
		case 2
%>
			<tr>
			<td align="left" width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">店舗名称</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selTenpo" style="width:100%"
			onchange="csChgSecondListValue(frmDownLoad.selBumon,frmDownLoad.selTenpo.selectedIndex,
			null,false,true,valSecond,txtSecond,cntSecond);">
<%
			call csMakeList(agstrSecond,0,1,request("selTenpo"),true,ubound(agstrSecond,2))
%>
			</select>
			</td>
			</tr>
			<tr>
			<td align="left" width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">部門名称</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selBumon"  style="width:100%">
			</select>
			</td>
			</tr>
			<tr>
			<td align="left" width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">科目名称</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selKamoku" style="width:100%">
<%
			call csMakeList(agstrKamoku,0,1,request("selKamoku"),true,ubound(agstrKamoku,2))
%>
			</select>
			</td>
			</tr>
			<script language="javascript">
			<!--
				
				document.frmDownLoad.selTenpo.onchange();
<%if request("selBumon") <> "999999999" then%>
    document.frmDownLoad.selBumon.value="<%=request("selBumon")%>"
<%end if%>
-->
			</script>
<%
		case 3
%>
			<tr>
			<td align="left" width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">条件設定</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%			'店舗ユーザはマスタDL不可とする－Ver 4.6.22
			if cint(Session("Wk_ComType"))=cint(CON_TENPO) then %>
				<input type="radio" value="3" onclick="sfList(3);" name="rdoSettei" checked>店舗
<%			else %>
				<%select case request("rdoSettei")
				case 0%>
				<input type="radio" value="0" onclick="sfList(0);" name="rdoSettei" checked>地区
				<input type="radio" value="1" onclick="sfList(1);" name="rdoSettei">業態
				<input type="radio" value="3" onclick="sfList(3);" name="rdoSettei">店舗
				<%case 1%>
				<input type="radio" value="0" onclick="sfList(0);" name="rdoSettei" >地区
				<input type="radio" value="1" onclick="sfList(1);" name="rdoSettei" checked>業態
				<input type="radio" value="3" onclick="sfList(3);" name="rdoSettei">店舗
				<%case 3%>
				<input type="radio" value="0" onclick="sfList(0);" name="rdoSettei" >地区
				<input type="radio" value="1" onclick="sfList(1);" name="rdoSettei">業態
				<input type="radio" value="3" onclick="sfList(3);" name="rdoSettei" checked>店舗
				<%end select%>
<%			end if %>
			</td>
			</tr>
			<tr>
			<td align="left" width="107px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white"><label id="labOya">地区</label></font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="Oya"></div>
			</td></tr>
			</table>
			<font id="Ko"></font>
			<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
				<tr>
				<td align="left" width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;<font color="white">科目名称</font></td>
				<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size=1 name="selKamoku" style="width:100%">
	<%
				call csMakeList(agstrKamoku,0,1,request("selKamoku"),true,ubound(agstrKamoku,2))
	%>
				</select>
				</td>
				</tr>
			</table>
			<script language="javascript">
			<!--
    <%				'店舗ユーザはマスタDL不可とする－Ver 4.6.22
    if cint(Session("Wk_ComType"))=cint(CON_TENPO) then %>
        sfList(3);
    document.frmDownLoad.selTenpo.value="<%=aglngTenpoCd%>";
    document.frmDownLoad.selTenpo.onchange();
    <%if request("selBumon") <> "999999999" then%>
        document.frmDownLoad.selBumon.value="<%=request("selBumon")%>";
    <%end if%>
<%				else %>
    sfList(<%=request("rdoSettei")%>);
    <%select case request("rdoSettei")
					case 0%>
						document.frmDownLoad.selTiku.value="<%=request("selTiku")%>";
    <%case 1%>
        document.frmDownLoad.selGyotai.value="<%=request("selGyotai")%>";
    <%case 3%>
        document.frmDownLoad.selTenpo.value="<%=request("selTenpo")%>";
    document.frmDownLoad.selTenpo.onchange();
    <%if request("selBumon") <> "999999999" then%>
        document.frmDownLoad.selBumon.value="<%=request("selBumon")%>";
    <%end if%>
<%end select%>
<%				end if %>
			-->
			</script>
<%		end select %>
		</table>
	<%else%>
		<input type="hidden" name="rdoSettei" value="<%=request("rdoSettei")%>">
		<input type="hidden" name="selTiku" value="<%=request("selTiku")%>">
		<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
		<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
		<input type="hidden" name="selBumon" value="<%=request("selBumon")%>">
		<input type="hidden" name="selKamoku" value="<%=request("selKamoku")%>">
	<%end if%>
	<%if agintYobikbn = 1 then '曜日選択 Rev 11.12.08%>
		<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td width="110px" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">&nbsp;<font color="white">曜日選択</font></td>
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkYobi1" value="1" <%if request("hidListSub") <> 1 or request("chkYobi1") = "1" then %> checked <% end if%>>日
				<input type="checkbox" name="chkYobi2" value="1" <%if request("hidListSub") <> 1 or request("chkYobi2") = "1" then %> checked <% end if%>>月
				<input type="checkbox" name="chkYobi3" value="1" <%if request("hidListSub") <> 1 or request("chkYobi3") = "1" then %> checked <% end if%>>火
				<input type="checkbox" name="chkYobi4" value="1" <%if request("hidListSub") <> 1 or request("chkYobi4") = "1" then %> checked <% end if%>>水
				<input type="checkbox" name="chkYobi5" value="1" <%if request("hidListSub") <> 1 or request("chkYobi5") = "1" then %> checked <% end if%>>木
				<input type="checkbox" name="chkYobi6" value="1" <%if request("hidListSub") <> 1 or request("chkYobi6") = "1" then %> checked <% end if%>>金
				<input type="checkbox" name="chkYobi7" value="1" <%if request("hidListSub") <> 1 or request("chkYobi7") = "1" then %> checked <% end if%>>土</td>	
	<%
	end if
		if cstr(Request("hidPhase"))="2" then		
			if request("hidSyukeiTaisyo") <> "" then
	%>		<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
			bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td width="110px" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">&nbsp;<font color="white">集計</font></td>
				<!--<td width="240px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
				チェックボックスクリック時にmeisai.aspをreloadする-->
			<!--	<%if request("rdoSyukei") = 0 then%>
					<input type="radio" name="rdoSyukei" value="0" onclick="document.frmDownLoad.hidDownLoad.value=0;document.frmDownLoad.submit()" checked>有り
					<input type="radio" name="rdoSyukei" value="1" onclick="document.frmDownLoad.hidDownLoad.value=0;document.frmDownLoad.submit()">無し</br>
				<%else%>
					<input type="radio" name="rdoSyukei" value="0" onclick="document.frmDownLoad.hidDownLoad.value=0;document.frmDownLoad.submit()">有り
					<input type="radio" name="rdoSyukei" value="1" onclick="document.frmDownLoad.hidDownLoad.value=0;document.frmDownLoad.submit()" checked>無し</br>
				<%end if%>-->

			<!--	<input type="radio" name="rdoSyukei" value="0">有り
				<input type="radio" name="rdoSyukei" value="1" checked>無し</br>
				</td>
			</tr>-->
			<td align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selSyukei" style="width:100%" 
				    onchange="if ((document.frmDownLoad.selSyukei.value=='NOSUM')==false)
							{document.frmDownLoad.rdoSyukei.value=0;document.frmDownLoad.hidDownLoad.value=0;
								document.frmDownLoad.submit()}
							else{if ((document.frmDownLoad.rdoSyukei.value==0)==true)
							{document.frmDownLoad.rdoSyukei.value=1;document.frmDownLoad.hidDownLoad.value=0;
								document.frmDownLoad.submit()}							
							}">
			<%if agintSyukeiCD = 999999 then%>
				<option value="NOSUM" selected>集計無し</option>
			<%else%>
				<option value="NOSUM">集計無し</option>
			<%end if%>
			
			<%if agintSyukeiCD = 99999 then%>
			<!--	<option value="NOSELECT" selected>パターン外集計</option>-->
			<%else%>
			<!--	<option value="NOSELECT">パターン外集計</option>-->
			<%end if%>
	<%
			call csMakeList(agstrComboName,0,1,agintSyukeiCD,false,aglngComboCnt)
	%>
			</select>
				<label><font color="<% = MASTER_TABLE_TITLE %>">■</font>の選択された項目単位で</br><font color="blown">■</font>の選択された項目を集計します</label>
			</td>
			</tr>
			</table>
	<%
			end if
		end if
	end if
	if request("rdoSyukei") = 1 then
%>		</br>
			<div align="center"><INPUT TYPE="button" style="width: 100px" value="全選択" onclick="afSentaku(1,<%=agintComboKbn%>);">
			<label>　　　</label>
			<INPUT TYPE="button" value="選択解除" style="width: 100px" onclick="afSentaku(0,<%=agintComboKbn%>);" id=button1 name=button1></div>
		</br>
<%	end if%>
	<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr height="25px" align="center">
		<td width="270px" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">&nbsp;
			<font color="white">テーブル名称</font></td>
		<td width="230px" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>"><%= Request("hidTblSubNm")%></td></tr>
<%	apintIdx = 0
	apintIdx2 = 0
	apintSyukeiFlg = 0
	Do until apintIdx > ubound(agstrField,2)
		if not(agstrField(0,apintIdx)="ﾕｰｻﾞID" or agstrField(0,apintIdx) = "登録ﾕｰｻﾞID" or agstrField(0,apintIdx)="修正ﾕｰｻﾞID" or agstrField(0,apintIdx)="企業反映ﾕｰｻﾞID") then
			apstrColor = MASTER_TABLE_TITLE
			if agintComType<>cint(CON_SIIRE) AND agintComType<>cint(CHOAI_KBN) then
				'集計対象項目はColor別
				for apintIdx3 = 0 to ubound(agstrTaisyo)
					if agstrField(0,apintIdx) = agstrTaisyo(apintIdx3) then
						apstrColor = "blown"
						apintSyukeiFlg = 1
						exit for
					else
						apstrColor = MASTER_TABLE_TITLE
					end if
				next
			end if
			if request("rdoSyukei") = 0 and apstrColor = MASTER_TABLE_TITLE then
				'集計有り時、集計条件項目のみチェック
				for apintIdx3 = 0 to ubound(agstrSyukeiChk,2)
					if agstrField(0,apintIdx) = agstrSyukeiChk(0,apintIdx3) then
						apstrChecked = "checked"
						exit for
					else
						apstrChecked = ""
					end if
				next
				'パターン無し時のみ項目選択可
				if request("selSyukei") <> "NOSELECT" then
					apstrValue = ""
				else
					apstrValue = ""
				end if
			else
				apstrChecked = "checked"
				'集計時は選択不可
				if request("rdoSyukei") = 0 then
					apstrValue = ""
				else
					apstrValue = ""
				end if
			end if
			%>
		<tr height="15px" align="center">
			<td width="270px" align="left" bgcolor="<% = apstrColor %>">&nbsp;
				<font color="white"><%= agstrField(0,apintIdx)%></font></td>
			<td width="230px" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="checkbox" name="chkField" <%=apstrChecked%> value="<%= agstrField(1,apintIdx)%>"
					onclick="asSetValue(<%= apintIdx2%>);" <%=apstrValue%>>
				<%if apstrChecked = "checked" then%>
					<input type="hidden" name="hidField" value="<%= agstrField(1,apintIdx)%>">
				<%else%>
					<input type="hidden" name="hidField" value="0">
				<%end if%>
			</td></tr>				
<%
			apintIdx2 = apintIdx2 + 1
		end if
		apintIdx = apintIdx + 1
	loop
	apintIdx = 0
%>
<%	'コンボ区分4(集計コンボのみ使用)の場合は各集計項目名称出力チェックボックス非表示 → 追加
	if agintComboKbn <> 2 and (agintComType<>cint(CON_SIIRE) Or agintComType<>cint(CHOAI_KBN)) _ 
	  and agintComboKbn <> 0 and agintComboKbn <> 4 then
		if request("rdoSyukei") = 0 then 
			apstrChecked = ""
			apstrValue = ""
		else
			apstrChecked = "checked"
			apstrValue = ""
		end if
		apintIdx = 1%>
		<tr height="15px" align="center">
			<td width="270px"align="left" bgcolor="<%=Master_Table_Title%>">&nbsp;
				<font color="white">地区名称</font></td>
			<td width="230px" align="center" bgcolor="<%=Master_Table_Field%>">
				<input type="checkbox" name="chkTiku" <%=apstrChecked%> <%=apstrValue%>></td>
		</tr>
		<tr height="15px" align="center">
			<td width="270px"align="left" bgcolor="<%=Master_Table_Title%>">&nbsp;
				<font color="white">業態名称</font></td>
			<td width="230px" align="center" bgcolor="<%=Master_Table_Field%>">
				<input type="checkbox" name="chkGyo" <%=apstrChecked%> <%=apstrValue%>></td>
		</tr>
		<tr height="15px" align="center">
			<td width="270px"align="left" bgcolor="<%=Master_Table_Title%>">&nbsp;
				<font color="white">店舗名称</font></td>
			<td width="230px" align="center" bgcolor="<%=Master_Table_Field%>">
				<input type="checkbox" name="chkTenpo" <%=apstrChecked%> <%=apstrValue%>></td>
		</tr>
<%	end if%>

<%	'コンボ区分5の場合、仕入先略称・部門名称・企業食材名称　を表示する(コンボ区分=1　＋　「仕入先略称、部門名称、企業食材名称」)
	If agintComboKbn = 5 then
		if request("rdoSyukei") = 0 then 
			apstrChecked = ""
			apstrValue = ""
		else
			apstrChecked = "checked"
			apstrValue = ""
		end if
		%>
		<tr height="15px" align="center">
			<td width="270px"align="left" bgcolor="<%=Master_Table_Title%>">&nbsp;
				<font color="white">仕入先略称</font></td>
			<td width="230px" align="center" bgcolor="<%=Master_Table_Field%>">
				<input type="checkbox" name="chkShiiresaki" <%=apstrChecked%> <%=apstrValue%>></td>
		</tr>
		<tr height="15px" align="center">
			<td width="270px"align="left" bgcolor="<%=Master_Table_Title%>">&nbsp;
				<font color="white">部門名称</font></td>
			<td width="230px" align="center" bgcolor="<%=Master_Table_Field%>">
				<input type="checkbox" name="chkBumon" <%=apstrChecked%> <%=apstrValue%>></td>
		</tr>
		<tr height="15px" align="center">
			<td width="270px"align="left" bgcolor="<%=Master_Table_Title%>">&nbsp;
				<font color="white">企業食材名称</font></td>
			<td width="230px" align="center" bgcolor="<%=Master_Table_Field%>">
				<input type="checkbox" name="chkKigyoShokuzai" <%=apstrChecked%> <%=apstrValue%>></td>
		</tr>
<%	End If%>

			<input type="hidden" name="hidDownLoad"       value="1">
			<input type="hidden" name="hidTblNm"          value="<%cwStr(agstrTblNm)%>">
			<input type="hidden" name="hidFileNm"         value="<%cwStr(agstrFileNm)%>">
			<input type="hidden" name="hidKeyNm"          value="<%cwStr(Request("hidKeyNm"))%>">
			<input type="hidden" name="hidSearchKey"      value="<%cwStr(Request("hidSearchKey"))%>">		
			<input type="hidden" name="hidSearchKey2"     value="<%cwStr(Request("hidSearchKey2"))%>">		
			<input type="hidden" name="hidGetuKbn"        value="<%cwStr(agGetuKbn)%>">
			<INPUT type="hidden" name="hidCombokbn"       value="<%cwStr(request("hidComboKbn"))%>">
			<INPUT type="hidden" name="hidSyukeiTaisyo"   value="<%cwStr(request("hidSyukeiTaisyo"))%>">
			<input type="hidden" name="hidKoumokusu"      value="<%cwStr(apintIdx2)%>">
			<input type="hidden" name="hidCombo"          value="<%cwStr(agintComboKbn)%>">
			<input type="hidden" name="hidPhase"          value="<%cwStr(Request("hidPhase"))%>">
			<input type="hidden" name="hidTblSubNm"       value="<%cwStr(Request("hidTblSubNm"))%>">
			<input type="hidden" name="selSerKigyo"       value="<%cwStr(Request("selSerKigyo"))%>">
			<input type="hidden" name="hidListSub"        value="1">
			<input type="hidden" name="hidChkFlg"         value="<%cwStr(apintSyukeiFlg)%>">
			<input type="hidden" name="hidHacchukbn"      value="<%cwStr(request("hidHacchukbn"))%>">
			<input type="hidden" name="hidYobikbn"        value="<%cwStr(request("hidYobikbn"))%>">
			<input type="hidden" name="hidPrivateInfoFlg" value="<%cwStr(request("hidPrivateInfoFlg"))%>">
			<input type="hidden" name="hidOfficialName"   value="<%cwStr(request("hidOfficialName"))%>">
	<%if agintComType<>cint(CON_SIIRE) AND agintComType<>cint(CHOAI_KBN) then%>
			<input type="hidden" name="rdoSyukei" value="<%=request("rdoSyukei")%>">
	<%else%>
			<input type="hidden" name="rdoSyukei" value="0">
	<%end if%>
		</table>
<%if request("rdoSyukei") = 1 then%>
		</br>
		<div align="center"><INPUT TYPE="button" style="width: 100px" value="全選択" onclick="afSentaku(1,<%=agintComboKbn%>);">
		<label>　　　</label>
		<INPUT TYPE="button" value="選択解除" style="width: 100px" onclick="afSentaku(0,<%=agintComboKbn%>);"></div>
<%end if%>
		</form>
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidCommandPhase" value="1"></form>
	</body>
</html>
<%

End sub
%>
<%
Sub asSetDate(apstrCtl)
'************************************************************************
'*  関数名　　: asSetDate() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/22 Ver 001 版数を001とする  by 山村
'*            : 2008/01/31 Rev 8.1.31 管理者のみ範囲指定：過去10年できるよう修正 by M.Iiduka
'*  更新履歴  : 2010/05/10 Rev 10.5.10 ログ出力処理追加 by 田坂
'************************************************************************
Dim apstrYear		'年
Dim apstrMonth      '月
Dim apstrDay        '日
Dim apstrTemp		'年月日
Dim apintTemp		'日
Dim apintIndx		'ｶｳﾝﾀ
Dim apintLimits     '日付過去範囲

	'初期日付取得
	if apstrCtl = "hidDayFrom" then
		if agintComType=cint(CON_SIIRE) Or agintComType=int(CHOAI_KBN) then
			apstrTemp = left(now,8) & "01"
		else
			if cint(agSearchKey2)=0 or cint(agSearchKey2)=2 then
				xStr ="select 締日 from M_企業 where 企業CD = " & aglngKigyoCd 
			else
				xStr ="select 決算日 from M_企業 where 企業CD = " & aglngKigyoCd
			end if
			if cfGetSearchData(xStr,apintTemp,true) <> SQL_SUCCESS then
		        Call csOutputLogTxt(err.number, "asSetDate(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
				call asDisplayMsg(99)
				exit sub
			end if
			if cint(apintTemp) < cint(DatePart("d",now)) then
				apstrTemp = dateadd("d",1,(left(now,8) & cfZeroFmt(apintTemp,2)))
			else
				if cint(apintTemp) = 99 then
					apstrTemp = left(now,8) & "01"
				else
					apstrTemp = dateadd("d",1,left(dateadd("m",-1,now),8) & cfZeroFmt(apintTemp,2))
				end if
			end if
		end if
	else
		apstrTemp = now()
	end if
	'年月日セット	
	apstrYear = DatePart("yyyy",apstrTemp)
	apstrMonth = DatePart("m",apstrTemp)
	apstrDay = DatePart("d",apstrTemp)
	
	'日付Fromの過去範囲設定(本年から何年前までか)
	If cstr(Session("ComType")) = CON_ASPIT Then
		apintLimits = 10
	Else
		apintLimits = 2
	End If
%>	
	<!--年セット-->
		<select size="1" id="Year" name="selYear" style="HEIGHT: 22px; WIDTH: 55px" onchange="asSetDate();">
	<%	for apintIndx = apstrYear-apintLimits to  apstrYear+1
			if cstr(apintIndx) = cstr(apstrYear) then %>
			    <option selected value=<%=apintIndx%>><%=apintIndx%></option>
		<%  else %>        
		        <option value=<%=apintIndx%>><%=apintIndx%></option>
		<%  end if
		next %>
		</select>
		<input type="hidden" name="hidDate"><label>年</label>
	
	<!--月セット-->
		<select size="1" id="Month" name="selMonth" style="HEIGHT: 22px; WIDTH: 40px" onchange="asSetDate();">
	<%	for apintIndx = 1 to  12
			if cstr(apintIndx) = cstr(apstrMonth) then 
	%>
			    <option selected value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%	else %>        
		        <option value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%  end if
		next 
	if cint(agGetuKbn)=0 then	%>		
		</select><label>月</label>
	<!--日セット-->
		<select size="1" id="Day" name="selDay" style="HEIGHT: 22px; WIDTH: 40px" onchange="asSetDate()">
	<%	for apintIndx = 1 to  31
			if cstr(apintIndx) = cstr(apstrDay) then
	%>
			    <option selected value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%  else  %>        
		        <option value=<%=cfZeroFmt(apintIndx,2)%>><%=apintIndx%></option>
		<%  end if
		next %>
		</select><label>日</label>&nbsp;
<%
	else	%>
		</select><label>月度</label>
	<%
	end if

end sub
%>
<%
function asGetField()
'************************************************************************
'*  関数名　　: asGetField 
'*  版数　　　: 001
'*  機能概要　: Fieldデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/05/21 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2010/05/10 Rev 10.5.10 ログ出力処理追加 by 田坂
'************************************************************************
Dim apstrResultFlg
	
	asGetField = false		'戻り値初期化
		
	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & agstrTblNm & "' " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngCnt,agstrField,true)
	
	select case apstrResultFlg
	case SQL_NG
		Call csOutputLogTxt(err.number, "asGetField(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(2)
	case else
		asGetField = true		'戻り値ｾｯﾄ	
	end select

end function

function afExistColumn(vTable,vColumn)
'************************************************************************
'*  関数名　　: asGetField 
'*  機能概要　: 指定したテーブルに指定した列が存在するか調べる
'*  引数　　　: vTable:テーブル、vColumn:列
'*  戻り値　　: True:存在する False:存在しない
'*  備考　　　:
'*  更新履歴  : 2010/05/11 Rev 10.5.11 新規作成 by 田坂
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xSysColumns()
	Dim xIdx

	afExistColumn = false
	
	'ﾌｨｰﾙﾄﾞ名取得
	xSql = "SELECT dbo.syscolumns.name " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & vTable & "' " 

	select case cfMkArraySearchData(xSql,xCnt,xSysColumns,true)
	case SQL_SUCCESS
		for xIdx = 0 to Ubound(xSysColumns,2)
			If xSysColumns(0,xIdx) = vColumn Then
				afExistColumn = true
				Exit Function
			End If
		Next
	case else
		Call csOutputLogTxt(err.number, "asGetField(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
	end select

end function
%>


<%
function afGetCombo(xKbn)
'************************************************************************
'*  関数名　　: afGetCombo 
'*  機能概要　: 条件別コンボ作成
'*  引数　　　: xKbn:コンボ区分
'*      　　　: 0:無し
'*      　　　: 1:地区・業態・店舗
'*      　　　: 2:店舗・部門・科目
'*      　　　: 3:地区・業態・店舗・部門・科目 
'*      　　　: 4:無し(集計ｺﾝﾎﾞ・各左記名称未使用)
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/05/21 Ver 001 版数を001とする  by 宮城
'*            : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*            : Rev 16.2.22  No.15_087 ＣＳＶＤＬのＤＬ項目追加 by 高木
'************************************************************************
Dim apintCnt
Dim apintindex
Dim apstrKamoku
Dim apstrSQLOya1
Dim apstrSQLOya2
Dim apstrSQLKo1
Dim apstrSQLKo2
Dim apstrSQLMago1
Dim apstrSQLMago2
Dim apintFirst
Dim apintReFirst
Dim apintSecond
Dim apintReSecond
Dim apintThird
Dim apintReThird
Dim apstrResultOya1
Dim apstrResultOya2
Dim apstrResultKo1
Dim apstrResultKo2
Dim apstrResultMago1
Dim apstrResultMago2
Dim apstrResult
dim xIdx

	afGetCombo = false
	
	if xKbn = 0 then 
		afGetCombo = false
		exit function
	end if

	'店舗ユーザはマスタDL不可とする－Ver 4.6.22
	if cint(Session("Wk_ComType"))=cint(CON_TENPO) then
	'店舗起動時
		select case xKbn
		case 1, 5
		'地区・業態・店舗
			apstrSQLOya1 = "select 地区CD,地区名称 from M_地区 where 企業CD = " & aglngKigyoCd & " order by 地区CD"
			apstrSQLOya2 = "select 業態CD,業態名称 from M_業態 where 企業CD = " & aglngKigyoCd & " order by 業態CD"
			apstrSQLKo1 = "select 店舗CD,店舗名称 From M_店舗 where 企業CD = " & aglngKigyoCd & " "
			apstrSQLKo1 = apstrSQLKo1 & "and 店舗CD = " & aglngTenpoCd & " order by 店舗CD"
		case 2
		'店舗・部門・科目
			apstrSQLKo1 = "select 店舗CD,店舗名称 From M_店舗 where 企業CD = " & aglngKigyoCd & " "
			apstrSQLKo1 = apstrSQLKo1 & "and 店舗CD = " & aglngTenpoCd & " order by 店舗CD"
			apstrSQLMago1 = "select 店舗CD,部門CD,部門名称 from M_部門 where 企業CD = " & aglngKigyoCd & " "
			apstrSQLMago1 = apstrSQLMago1 & "and 店舗CD = " & aglngTenpoCd & " order by 店舗CD,部門CD"
		case 3
		'地区・業態・店舗・部門・科目
			apstrSQLOya1 = "select 地区CD,地区名称 from M_地区 where 企業CD = " & aglngKigyoCd & " order by 地区CD"
			apstrSQLOya2 = "select 業態CD,業態名称 from M_業態 where 企業CD = " & aglngKigyoCd & " order by 業態CD"
			apstrSQLKo1 = "select 店舗CD,店舗名称 From M_店舗 where 企業CD = " & aglngKigyoCd & " "
			apstrSQLKo1 = apstrSQLKo1 & "and 店舗CD = " & aglngTenpoCd & " order by 店舗CD"
			apstrSQLMago1 = "select 店舗CD,部門CD,部門名称 from M_部門 where 企業CD = " & aglngKigyoCd & " "
			apstrSQLMago1 = apstrSQLMago1 & "and 店舗CD = " & aglngTenpoCd & " order by 店舗CD,部門CD"
		end select
	else 
	'店舗以外起動時
        '地区
		apstrSQLOya1 = "select M_地区.地区CD,地区名称 from M_地区 "
		Select Case Right(Session("PROCID"),1)
		Case 1
		'FCジーログイン時
			apstrSQLOya1 = apstrSQLOya1 & " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 " 
			apstrSQLOya1 = apstrSQLOya1 & " ON M_地区.企業CD=M_店舗.企業CD AND M_地区.地区CD=M_店舗.地区CD" 
		Case 3
		'SVRログイン時
	        apstrSQLOya1 = apstrSQLOya1 & "    INNER JOIN (  "
	        apstrSQLOya1 = apstrSQLOya1 & "        SELECT "
	        apstrSQLOya1 = apstrSQLOya1 & "              M_SVR担当店舗.企業CD "
	        apstrSQLOya1 = apstrSQLOya1 & "             ,M_SVR担当店舗.店舗CD "
	        apstrSQLOya1 = apstrSQLOya1 & "             ,M_店舗.地区CD "
	        apstrSQLOya1 = apstrSQLOya1 & "        FROM "
	        apstrSQLOya1 = apstrSQLOya1 & "            M_SVR担当店舗 "
	        apstrSQLOya1 = apstrSQLOya1 & "            , M_店舗 "
	        apstrSQLOya1 = apstrSQLOya1 & "        WHERE "
	        apstrSQLOya1 = apstrSQLOya1 & "            M_SVR担当店舗.企業CD = M_店舗.企業CD "
	        apstrSQLOya1 = apstrSQLOya1 & "            AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD "
	        apstrSQLOya1 = apstrSQLOya1 & "            AND ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
	        apstrSQLOya1 = apstrSQLOya1 & "            AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
	        apstrSQLOya1 = apstrSQLOya1 & "    ) M_SVR担当店舗  "
	        apstrSQLOya1 = apstrSQLOya1 & "        ON M_地区.企業CD = M_SVR担当店舗.企業CD  "
	        apstrSQLOya1 = apstrSQLOya1 & "        AND M_地区.地区CD = M_SVR担当店舗.地区CD  "
		End Select
		
		if Right(Session("PROCID"),1) <> 3 then
		'SVRログイン時以外
			apstrSQLOya1 = apstrSQLOya1 & " where M_地区.企業CD = " & aglngKigyoCd 
		end if
		apstrSQLOya1 = apstrSQLOya1 & " GROUP BY M_地区.企業CD,M_地区.地区CD,地区名称 order by M_地区.企業CD,M_地区.地区CD"
			
			
        '業態
		apstrSQLOya2 = "select M_業態.業態CD,業態名称 from M_業態 "
		Select Case Right(Session("PROCID"),1)
		Case 1
		'FCジーログイン時
			apstrSQLOya2 = apstrSQLOya2 & " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 " 
			apstrSQLOya2 = apstrSQLOya2 & " ON M_業態.企業CD=M_店舗.企業CD AND M_業態.業態CD=M_店舗.業態CD" 
		Case 3
		'SVRログイン時
	        apstrSQLOya2 = apstrSQLOya2 & "    INNER JOIN (  "
	        apstrSQLOya2 = apstrSQLOya2 & "        SELECT "
	        apstrSQLOya2 = apstrSQLOya2 & "              M_SVR担当店舗.企業CD "
	        apstrSQLOya2 = apstrSQLOya2 & "             ,M_SVR担当店舗.店舗CD "
	        apstrSQLOya2 = apstrSQLOya2 & "             ,M_店舗.業態CD "
	        apstrSQLOya2 = apstrSQLOya2 & "        FROM "
	        apstrSQLOya2 = apstrSQLOya2 & "            M_SVR担当店舗 "
	        apstrSQLOya2 = apstrSQLOya2 & "            , M_店舗 "
	        apstrSQLOya2 = apstrSQLOya2 & "        WHERE "
	        apstrSQLOya2 = apstrSQLOya2 & "            M_SVR担当店舗.企業CD = M_店舗.企業CD "
	        apstrSQLOya2 = apstrSQLOya2 & "            AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD "
	        apstrSQLOya2 = apstrSQLOya2 & "            AND ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
	        apstrSQLOya2 = apstrSQLOya2 & "            AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
	        apstrSQLOya2 = apstrSQLOya2 & "    ) M_SVR担当店舗  "
	        apstrSQLOya2 = apstrSQLOya2 & "        ON M_業態.企業CD = M_SVR担当店舗.企業CD  "
	        apstrSQLOya2 = apstrSQLOya2 & "        AND M_業態.業態CD = M_SVR担当店舗.業態CD  "
		End Select
		if Right(Session("PROCID"),1) <> 3 then
		'SVRログイン時以外
			apstrSQLOya2 = apstrSQLOya2 & " where M_業態.企業CD = " & aglngKigyoCd 
		end if
		apstrSQLOya2 = apstrSQLOya2 & " GROUP BY M_業態.企業CD,M_業態.業態CD,業態名称  order by M_業態.企業CD,M_業態.業態CD"
			
        '店舗
		apstrSQLKo1 = "select M_店舗.店舗CD,M_店舗.店舗名称 From M_店舗 "'where 企業CD = " & aglngKigyoCd
		Select Case Right(Session("PROCID"),1)
		Case 1
		'FCジーログイン時
		    apstrSQLKo1 = apstrSQLKo1 & " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗2 " 
		    apstrSQLKo1 = apstrSQLKo1 & " ON M_店舗.企業CD=M_店舗2.企業CD AND M_店舗.店舗CD=M_店舗2.店舗CD " 
		Case 3
		'SVRログイン時はSQLは作成せずに共通関数で店舗配列を取得
		End Select
			
	    '基準日取得
	    Dim xKijunbi
	    Select Case cfGetKijunbi(aglngKigyoCd, xKijunbi, True)
	    	Case SQL_NG, SQL_DATA_NONE
	    		Call csOutputLogTxt(err.number, "afGetCombo:基準日取得ｴﾗｰ(" & err.Description & ")", "Error",Session("PROCID"))
	    		call asDisplayMsg(99)
	    		Exit Function
	    End Select

	    apstrSQLKo1 = apstrSQLKo1 & " LEFT JOIN M_企業修正 "
	    apstrSQLKo1 = apstrSQLKo1 & "   ON  M_店舗.企業CD = M_企業修正.企業CD"
	    apstrSQLKo1 = apstrSQLKo1 & " LEFT JOIN M_店舗詳細 "
	    apstrSQLKo1 = apstrSQLKo1 & "   ON  M_店舗.企業CD = M_店舗詳細.企業CD "
	    apstrSQLKo1 = apstrSQLKo1 & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD "	
	    apstrSQLKo1 = apstrSQLKo1 & " WHERE (CASE WHEN M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' "
	    apstrSQLKo1 = apstrSQLKo1 & "       THEN CONVERT(VARCHAR,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    apstrSQLKo1 = apstrSQLKo1 & "       ELSE '9999/99/99' END)>='" & xKijunbi & "'"	
	    apstrSQLKo1 = apstrSQLKo1 & "   AND M_店舗.企業CD=" & aglngKigyoCd
		apstrSQLKo1 = apstrSQLKo1 & " order by M_店舗.店舗CD"
			
        '部門
		apstrSQLMago1 =""
		apstrSQLMago1 = apstrSQLMago1 & "SELECT "
		if Right(Session("PROCID"),1) =3 then
			apstrSQLMago1 = apstrSQLMago1 & "      CASE  "
			apstrSQLMago1 = apstrSQLMago1 & "        WHEN M_部門.企業CD = 12345678  "
			apstrSQLMago1 = apstrSQLMago1 & "        THEN '00000000' +  "
			apstrSQLMago1 = apstrSQLMago1 & "    RIGHT ('000' + CONVERT(VARCHAR, M_部門.店舗CD), 4)  "
			apstrSQLMago1 = apstrSQLMago1 & "    ELSE  "
			apstrSQLMago1 = apstrSQLMago1 & "    RIGHT ('0000000' + CONVERT(VARCHAR, M_部門.企業CD), 8) +  "
			apstrSQLMago1 = apstrSQLMago1 & "    RIGHT ('000' + CONVERT(VARCHAR, M_部門.店舗CD), 4)  "
			apstrSQLMago1 = apstrSQLMago1 & "    END AS 店舗CD "
		else
			apstrSQLMago1 = apstrSQLMago1 & "    M_部門.店舗CD "
		end if
		apstrSQLMago1 = apstrSQLMago1 & ",M_部門.部門CD,部門名称 "
		apstrSQLMago1 = apstrSQLMago1 & "     , CASE WHEN M_部門.企業CD = " & aglngKigyoCd
		apstrSQLMago1 = apstrSQLMago1 & "            THEN 0"
		apstrSQLMago1 = apstrSQLMago1 & "            ELSE M_部門.企業CD"
		apstrSQLMago1 = apstrSQLMago1 & "        END AS 表示順"
		apstrSQLMago1 = apstrSQLMago1 & " from M_部門 "
		Select Case Right(Session("PROCID"),1)
		Case 1
		'FCジーログイン時
			apstrSQLMago1 = apstrSQLMago1 & " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 " 
			apstrSQLMago1 = apstrSQLMago1 & " ON M_部門.企業CD=M_店舗.企業CD AND M_部門.店舗CD=M_店舗.店舗CD" 
		Case 3
		'SVRログイン時
	        apstrSQLMago1 = apstrSQLMago1 & "    INNER JOIN (  "
	        apstrSQLMago1 = apstrSQLMago1 & "        SELECT "
	        apstrSQLMago1 = apstrSQLMago1 & "              M_SVR担当店舗.企業CD "
	        apstrSQLMago1 = apstrSQLMago1 & "            , M_SVR担当店舗.店舗CD  "
	        apstrSQLMago1 = apstrSQLMago1 & "        FROM "
	        apstrSQLMago1 = apstrSQLMago1 & "            M_SVR担当店舗  "
	        apstrSQLMago1 = apstrSQLMago1 & "        WHERE "
	        apstrSQLMago1 = apstrSQLMago1 & "            ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
	        apstrSQLMago1 = apstrSQLMago1 & "            AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
	        apstrSQLMago1 = apstrSQLMago1 & "    ) M_SVR担当店舗  "
	        apstrSQLMago1 = apstrSQLMago1 & "        ON M_部門.企業CD = M_SVR担当店舗.企業CD  "
	        apstrSQLMago1 = apstrSQLMago1 & "        AND M_部門.店舗CD = M_SVR担当店舗.店舗CD  "
		End Select
        If Right(Session("PROCID"),1) <> 3 Then
		    apstrSQLMago1 = apstrSQLMago1 & " where M_部門.企業CD = " & aglngKigyoCd 
		End If
		apstrSQLMago1 = apstrSQLMago1 & " order by 表示順,M_部門.店舗CD,M_部門.部門CD"
	end if

	if xKbn > 1 And xKbn < 5 then
		apstrKamoku = "SELECT M_科目.科目CD,M_科目.科目名称 FROM M_科目 "
		Select Case Right(Session("PROCID"),1)
		Case 1
		'FCジーログイン時
			apstrKamoku = apstrKamoku & " INNER JOIN (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & agFcSeeKigyoCd & ") M_店舗 " 
			apstrKamoku = apstrKamoku & " ON M_科目.企業CD=M_店舗.企業CD " 
		Case 3
		'SVRログイン時
	        apstrKamoku = apstrKamoku & "    INNER JOIN (  "
	        apstrKamoku = apstrKamoku & "        SELECT "
	        apstrKamoku = apstrKamoku & "              M_SVR担当店舗.企業CD "
	        apstrKamoku = apstrKamoku & "        FROM "
	        apstrKamoku = apstrKamoku & "            M_SVR担当店舗  "
	        apstrKamoku = apstrKamoku & "        WHERE "
	        apstrKamoku = apstrKamoku & "            ﾛｸﾞｲﾝ企業CD = " & aglngKigyoCd & " "
	        apstrKamoku = apstrKamoku & "            AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LogonID") & "' "
	        apstrKamoku = apstrKamoku & "    ) M_SVR担当店舗  "
	        apstrKamoku = apstrKamoku & "        ON M_科目.企業CD = M_SVR担当店舗.企業CD  "
		End Select
		if Right(Session("PROCID"),1) <> 3 then
		'SVRログイン時以外
			apstrKamoku = apstrKamoku & " WHERE M_科目.企業CD = " & aglngKigyoCd
		end if
		apstrKamoku = apstrKamoku & " GROUP BY M_科目.企業CD,M_科目.科目CD,M_科目.科目名称 order by M_科目.企業CD,M_科目.科目CD"

	
		select case cfMkArraySearchData(apstrKamoku,apintCnt,agstrKamoku,true)
		case SQL_NG
		'エラー
		    Call csOutputLogTxt(err.number, "afGetCombo(" & err.Description & ")" & "：" & apstrKamoku, "Error",Session("PROCID"))
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			redim preserve agstrKamoku(1,0)
			agstrKamoku(0,0) = "NOSELECT"
			agstrKamoku(1,0) = "選択無し"
		end select
	end if

	for apintindex = 0 to 3 
		
		select case apintindex
		case 0
			if xKbn <> 2 then
				apstrResultOya1 = cfMkArraySearchData(apstrSQLOya1,apintFirst,agstrFirst,true)
				apstrResult = apstrResultOya1
			else
				apstrResult = SQL_SUCCESS
			end if
		case 1
			if xKbn <> 2 then
				apstrResultOya2 = cfMkArraySearchData(apstrSQLOya2,apintReFirst,agstrReFirst,true)
				apstrResult = apstrResultOya2
			else
				apstrResult = SQL_SUCCESS
			end if
		case 2
		    If Right(Session("PROCID"),1) = 3 Then
		    'SVRログイン時
	            '担当店舗配列を取得
    	        apstrResultKo1 = cfGetTenpoSVR(aglngKigyoCd, Session("LogonID"),xKijunbi, "", apintSecond, agstrSecond, True)
			    apstrResult = apstrResultKo1
			    'cfGetTenpoSVRで取得すると店舗CDが企業CD&店舗CDになっているので企業CDを削る
			    if apstrResult = SQL_SUCCESS then
					for xIdx = 0 to ubound(agstrSecond,2)
						agstrSecond(0,xIdx)=right(agstrSecond(0,xIdx),4)
					next
			    end if
		    Else
		    'SVR以外ログイン時
			    apstrResultKo1 = cfMkArraySearchData(apstrSQLKo1,apintSecond,agstrSecond,true)
			    apstrResult = apstrResultKo1
		    End If
		case 3
			If Not(xKbn = 1 Or xKbn = 5) Then
				apstrResultMago1 = cfMkArraySearchData(apstrSQLMago1,apintThird,agstrThird,true)
				apstrResult = apstrResultMago1
			Else
				apstrResult = SQL_SUCCESS
			End If
		end select
		
		select case apstrResult
		case SQL_NG
		'エラー
		    Call csOutputLogTxt(err.number, "afGetCombo(" & err.Description & ")", "Error",Session("PROCID"))
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			select case apintindex
			case 0
				call asDisplayMsg(15)
				exit function
			case 1
				call asDisplayMsg(16)
				exit function
			case 2
				call asDisplayMsg(14)
				exit function
			case 3
				redim preserve agstrThird(1,0)
				agstrThird(0,0) = "NOSELECT"
				agstrThird(1,0) = "選択無し"
			end select
		end select
	next
	
	If Not(xKbn = 1 Or xKbn = 5) Then
		'-----第１階層
		call csMoveArray(agstrSecond,cgintFirst)							'配列セット
		'-------------第２階層
		cgstrSecondValueNm	= "valSecond"								'第２階層リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtSecond"								'第２階層リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntSecond"								'第２階層リストカウント JAVA格納配列名
		call csMoveArray(agstrThird,cgintSecond)						'配列セット
		If Right(Session("PROCID"),1) = 3 Then 
			call csMakeSecondArray(apstrResultMago1,apintSecond,3,0,1,2)	'Java配列セット
		else
			call csMakeSecondArray(apstrResultMago1,apintSecond,0,0,1,2)	'Java配列セット
		end if
		call csResetSel
	End If
	
	'ﾃｰﾌﾞﾙ毎に設定されているﾃｰﾌﾞﾙ集計管理を参照し、コンボボックスを作成
	agstrSyukeiComboName = agstrTblNm
	
	xstr = "select 集計CD,集計名称 from M_ﾃｰﾌﾞﾙ集計管理 where ﾃｰﾌﾞﾙ名称 = '" & agstrSyukeiComboName & "' "
	xstr = xstr & "Group by 集計CD,集計名称 "

	select case cfMkArraySearchData(xstr,aglngComboCnt,agstrComboName,true)
	case SQL_NG
	'エラー
	    Call csOutputLogTxt(err.number, "afGetCombo(" & err.Description & ")" & "：" & xstr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		redim preserve agstrComboName(0,0)
	end select

	'初回検索時、又はﾃｰﾌﾞﾙ集計管理登録無し時はパターン無しがDefault
	select case agintSyukeiCD
	case "NOSELECT"
		agintSyukeiCD = 99999
	case "NOSUM"
		agintSyukeiCD = 999999
	case ""
		agintSyukeiCD = 999999
	end select

	xstr = "select 集計条件項目 from M_ﾃｰﾌﾞﾙ集計管理 where ﾃｰﾌﾞﾙ名称 = '" & agstrSyukeiComboName & "' "
	xstr = xstr & "AND 集計CD = " & agintSyukeiCD & " order by ID"
	select case cfMkArraySearchData(xstr,apintCnt,agstrSyukeiChk,true)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetCombo(" & err.Description & ")" & "：" & xstr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		redim preserve agstrSyukeiChk(0,0)
	end select

	'関数呼出
	call csChgSecondListValue()
		
	afGetCombo = true
	
end function
%>
<%
Sub asMakeListHtml()
'************************************************************************
'*  関数名　　: asMakeListHtml 
'*  版数　　　: 001
'*  機能概要　: 条件別HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/21 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintindex	
%>
<script language="javascript">
<!--
    var xHTML
	
    function sfList(xFlg){
        switch(xFlg){
            //地区選択時
            case 0:
                Ko.innerHTML="";
                xHTML = "<select name='selTiku' style='width:100%'>";
                xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>";
                <%for apintindex = 0 to ubound(agstrFirst,2)%>
                    xHTML = xHTML + "<option value='<%=agstrFirst(0,apintindex)%>'><%=agstrFirst(1,apintindex)%></option>";
                <%next%>
                xHTML = xHTML + "</select>";
                xHTML = xHTML + "<input type='hidden' name='selTenpo' value='NOSELECT'>";
                xHTML = xHTML + "<input type='hidden' name='selBumon' value='NOSELECT'>";
                Oya.innerHTML=xHTML;
                labOya.innerHTML="地区名称";
                return true;
                //業態選択時
            case 1:
                Ko.innerHTML="";
                xHTML = "<select name='selGyotai' style='width:100%'>";
                xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>";
                <%for apintindex = 0 to ubound(agstrReFirst,2)%>
                    xHTML = xHTML + "<option value='<%=agstrReFirst(0,apintindex)%>'><%=agstrReFirst(1,apintindex)%></option>";
                <%next%>
                xHTML = xHTML + "</select>";
                xHTML = xHTML + "<input type='hidden' name='selTenpo' value='NOSELECT'>";
                xHTML = xHTML + "<input type='hidden' name='selBumon' value='NOSELECT'>";
                Oya.innerHTML=xHTML;
                labOya.innerHTML="業態名称";
                return true;
                //店舗選択時(部門無)
            case 2:
                xHTML ="<select name='selTenpo' style='width:100%'>";

                <%		'店舗ユーザはマスタDL不可とする－Ver 4.6.22
                if cint(Session("Wk_ComType"))=cint(CON_TENPO) then %>
                    <%for apintindex = 0 to ubound(agstrSecond,2)%>
                        xHTML = xHTML + "<option value='<%=agstrSecond(0,apintindex)%>' selected><%=agstrSecond(1,apintindex)%></option>";
                <%next%>
    <%		else %>
                xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>";
                <%for apintindex = 0 to ubound(agstrSecond,2)%>
                    xHTML = xHTML + "<option value='<%=agstrSecond(0,apintindex)%>'><%=agstrSecond(1,apintindex)%></option>";
                <%next%>
    <%		end if %>

            xHTML = xHTML + "</select>"
        xHTML = xHTML + "<input type='hidden' name='selTiku' value='NOSELECT'>";
                xHTML = xHTML + "<input type='hidden' name='selGyotai' value='NOSELECT'>";
                Oya.innerHTML=xHTML;
                labOya.innerHTML="店舗名称";
                return true;
                //店舗選択時(部門有)
            case 3:
                xHTML ="<table WIDTH='500px' ALIGN='center' BORDER=1 CELLSPACING=1 CELLPADDING=0 bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' "
                xHTML = xHTML + "bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>"
                xHTML = xHTML + "<tr><td align='left' width='110px' bgcolor='<% = MASTER_TABLE_TITLE %>'>&nbsp;<font color='white'>部門名称</font></td>"
                xHTML = xHTML + "<td align='left' bgcolor='<% = MASTER_TABLE_FIELD %>'>"
                xHTML = xHTML + "<select size=1 name='selBumon' style='width:100%'>"
                xHTML = xHTML + "</select></td></tr></table>"
                Ko.innerHTML=xHTML;
		
                xHTML ="<select name='selTenpo' style='width:100%' "
                xHTML = xHTML + "onchange='csChgSecondListValue(frmDownLoad.selBumon,frmDownLoad.selTenpo.selectedIndex,"
                xHTML = xHTML + "null,true,true,valSecond,txtSecond,cntSecond);'>"

        <%		'店舗ユーザはマスタDL不可とする－Ver 4.6.22
                if cint(Session("Wk_ComType"))=cint(CON_TENPO) then %>
                    <%for apintindex = 0 to ubound(agstrSecond,2)%>
                        xHTML = xHTML + "<option value='<%=agstrSecond(0,apintindex)%>' selected><%=agstrSecond(1,apintindex)%></option>";
                <%next%>
    <%		else %>
                xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
                <%for apintindex = 0 to ubound(agstrSecond,2)%>
                    xHTML = xHTML + "<option value='<%=agstrSecond(0,apintindex)%>'><%=agstrSecond(1,apintindex)%></option>"
                <%next%>
    <%		end if %>

            xHTML = xHTML + "</select>"
        xHTML = xHTML + "<input type='hidden' name='selTiku' value='NOSELECT'>"
                xHTML = xHTML + "<input type='hidden' name='selGyotai' value='NOSELECT'>"
                Oya.innerHTML=xHTML;
                labOya.innerHTML="店舗名称"
                document.frmDownLoad.selTenpo.onchange();
                return true;		
        }
    }
    -->
</script>
<%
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
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2011/03/29 Rev 11.3.29 発注テーブル対応 by 宮本
'*  更新履歴  : 2017/04/06 Rev 17.4.6  DL件数チェック追加 by 樋野
'************************************************************************

Dim apstrMsg
Dim apintIdx

	select case apintMsgCd
	case 1
		apstrMsg = "対象データはありませんでした"
	case 2
		apstrMsg = "テーブル『" & agstrTblNm & "』が存在しません"
	case 3
		apstrMsg = "ダウンロード対象データが存在しません"
	case 4
		apstrMsg = "出力件数が多すぎます。絞込条件を再入力してください"
	case 10
		apstrMsg = "CABファイルの作成に失敗しました"
	case 11
		apstrMsg = "企業仕入先マスタが登録されていません"
	case 12
		apstrMsg = "企業が選択されていません"
	case 13
		apstrMsg = "営業所マスタが登録されていません"
	case 14
		apstrMsg = "店舗マスタが登録されていません"
	case 15
		apstrMsg = "地区マスタが登録されていません"
	case 16
		apstrMsg = "業態マスタが登録されていません"
	case 17
		apstrMsg = "地区と店舗が一致していません"
	case 18
		apstrMsg = "業態と店舗が一致していません"
	case 19
		apstrMsg = "配送部門が選択されていません"
	case 20
		apstrMsg = "処理がタイムアウトになりました<br>対象データが多い可能性があります。条件を絞って実行してみてください"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="frmCommand.submit();">
	<table width=100% height=90%>
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>

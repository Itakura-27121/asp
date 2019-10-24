<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai.asp
'*  機能概要	: 明細画面を表示
'*  備考		:
'*  更新履歴	: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*				: 2005/05/09 Ver 002 科目対応  by toho大森
'*				: 2005/06/20 Ver 003 金額計算時に発注入数を加味するように修正  by toho大森
'*				: 2005/06/22 Ver 004 更新対象ワークを変更(WH_週間発注入力2)  by toho大森
'*				: 2005/06/28 Ver 005 金額計算時に発注入数を加味するように修正⇒バグ対応  by toho大森
'*				: 2005/07/08 Ver 006 新旧配送パターン対応  by toho大森
'*				: 2008/11/05 Rev 8.11.5 配送ｾﾝﾀｰの配送ﾊﾟﾀｰﾝに対して店舗-配送設定がない場合、処理終了するバグ対応 by M.Iiduka
'*				: 2009/10/21 Rev 9.10.21 当日発注の締時間取得ができない場合のバグ修正 by yamamura
'*				: 2011/03/09 Rev 11.3.9 配送部門が存在する場合に発注数が正しく取得できないバグ修正 by 鈴木
'*				: 2011/05/10 Rev 11.5.10	在庫数を追加表示 by 高木
'*				: Rev 12.6.1 業態発注分類を選択して計算値セットでエラーとなるバグ修正 by 鈴木
'*              : Rev 12.6.26 発注ログ出力 by 鈴木
'*              : Rev 13.2.26 店舗仕入先選択が存在しない店舗の場合、発注入力において配送センター発注も含め検索無しとなるバグ修正 by 鈴木
'*              :             配送部門で当日納品設定が存在する場合に発注可能な納品日でも入力できないバグ修正  by 鈴木
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<%

Dim aglngKigyoCd			'企業CD
Dim aglngChikuCd			'地区CD
Dim aglngTenpoCd			'店舗CD
Dim agintTenpoKbn			'店舗区分
Dim aglngBumonCd			'部門CD
Dim aglngKamokuCd			'科目CD
Dim agstrHaisoKbn			'配送区分(0:通常仕入先, 1:配送部門)

Dim aglngHBunruiCd			'発注分類CD
Dim aglngBunruiCd			'大分類CD
Dim aglngGyosyaCd			'仕入先CD
Dim agstrUserID				'ﾕｰｻﾞID
Dim agstrWkTime				'WK登録用作成日時
Dim agintHyojiKensu			'1ﾍﾟｰｼﾞの最大表示件数
Dim agstrHyojiResult		'改ﾍﾟｰｼﾞ判断ﾌﾗｸﾞ
Dim aglngRecNum				'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
Dim aglngRecCnt				'ﾚｺｰﾄﾞ件数
Dim agstrBaseDay			'基点日
Dim agstrHattyuDay			'発注日
Dim agintPhase				'ﾌｪｰｽﾞ
Dim agstrSessionID			'ｾｯｼｮﾝID
Dim agstrWkData()			'WKから取得したﾃﾞｰﾀ(表示用)
Dim agintWkFlg				'WK作成ﾌﾗｸﾞ
Dim agstrShimeOut()			'締時間を過ぎた仕入先

Dim agErrCnt				'更新不可仕入先件数

Dim agintSearch				'検索対象
Dim agintSort				'ソート順

Dim agResWKTime

Dim agintZaikoHyouziKbn		'--- 在庫数表示区分

	'ﾒｲﾝ処理
	Call asMain
	Call cfSrchWriteEndLog(True, agResWKTime)

Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	Server.ScriptTimeout=600

	aglngKigyoCd    = Session("wk_ComCd")         '企業CD
	aglngTenpoCd    = Request("hidTenpoCd")       '店舗CD
	agintTenpoKbn   = Request("hidTenpoKbn")      '店舗区分
	aglngBumonCd    = Request("hidBumonCd")       '部門CD
	aglngKamokuCd   = Request("hidKamokuCd")      '科目CD
	if aglngKamokuCd = "" then 	aglngKamokuCd = 0

	agstrUserID     = Session("LogonID")          'ﾛｸﾞｲﾝﾕｰｻﾞID
	aglngRecNum     = Request("hidRecNum")        'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	agintHyojiKensu = Request("selKensu")         '表示件数
	agintPhase      = Request("hidPhase")         'ﾌｪｰｽﾞ
	agstrHattyuDay  = Request("hidHatthuDay")     '発注日
	agstrBaseDay    = Request("hidBaseDay")       '基点日
	agstrWkTime     = Request("hidWkTime")        'WK登録用作成日時
	aglngHBunruiCd  = Request("selHBunrui")       '発注分類CD
	aglngBunruiCd   = Request("selDaibunrui")     '大分類CD
	aglngGyosyaCd   = right(Request("selShiiresaki"),8)	'仕入先CDまたは配送部門CD
	if aglngGyosyaCd = "00000000" or aglngGyosyaCd = ""  then
		aglngGyosyaCd = "0"
	end if
	if left(aglngGyosyaCd,1) = "h" then
	'配送部門CDが検索条件
		aglngGyosyaCd = right(aglngGyosyaCd,len(aglngGyosyaCd)-1)
		agstrHaisoKbn = "1"
	else
	'仕入先CDが検索条件
		agstrHaisoKbn = "0"
	end if
		
	'M_店舗から地区CDを抽出
	xStr = "SELECT 地区CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
	select case cfGetSearchData(xStr,aglngChikuCd,true)
	case SQL_DATA_NONE,SQL_NG
	'エラー
		exit sub
	end select

	'--- 在庫数表示区分を取得
	xStr = "SELECT 在庫数表示区分 FROM M_発注入力項目設定 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd 
	select case cfGetSearchData(xStr,agintZaikoHyouziKbn,True)
	case SQL_NG
	'エラー
		exit sub
	case SQL_DATA_NONE
		agintZaikoHyouziKbn = "0"
	end select	

	agstrSessionID = Session.SessionID        'SESSIONID
	agintWkFlg     = Request("hidWkCreate")   'WK作成ﾌﾗｸﾞ
	agintSearch    = Request("hidSearch")     '検索対象(0:全て、1:食材計算分のみ)
	agintSort      = Request("rdoSort")       'ソート順

	if agstrWkTime = "" then
		agstrWkTime = Format(Now,"yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
	end if

	if agintWkFlg = "1" then
		'操作監視履歴作成処理－検索実行時にログ作成
		agResWKTime = Format(Now,"yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
		call cfSrchWriteLog(true,agResWKTime)
		
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_H
'☆☆☆　Satus表示　☆☆☆☆
		
		'操作ログ出力(検索開始時)
        Call asPutUserActionLog_Search_Start(Request("hidZumi"), agintHyojiKensu, agintSearch, aglngHBunruiCd, agstrHaisoKbn, aglngGyosyaCd, aglngBunruiCd, agstrBaseDay)
        
		'WK作成
		if Not(afCreateWK) then
			exit sub
		end if

		'計算値セットの場合のみ食材計算結果値を反映
		if Request("hidZumi") = "2" then
			if Not(afSetCalcData) then
				exit sub
			end if
		end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	else
		select case agintPhase
		case 1,0
'☆☆☆　Satus表示　☆☆☆☆
'ダミー
			call csSetPGSTATUS_Dummy
'☆☆☆　Satus表示　☆☆☆☆
			'WKの更新
			if Not(afUpdateWK) then
				exit sub
			end if
		case 3
'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_H
'☆☆☆　Satus表示　☆☆☆☆
			'WKの更新
			if Not(afUpdateWK) then
				exit sub
			end if
			'WK→H_発注F
'			if Not(afUpdateYoteiF) then
			if Not(afUpdateHacchuF) then
				exit sub
			else
				call asDisplayMsg(1)
				exit sub
			end if
		end select
	end if	

	'WKﾃﾞｰﾀ取得
	If Not(afGetWK) Then
		Exit Sub
	End If
	
	If (agintWkFlg = "1") Then
        '操作ログ出力(検索終了時)
        Call asPutUserActionLog_Search_End(aglngRecCnt)
	End If

'☆☆☆　Satus表示　☆☆☆☆
	if agintWkFlg = "1" then
		call csSetPGSTATUS_F
	end if
'☆☆☆　Satus表示　☆☆☆☆

	'HTML作成
	call asMakeHTML
	
End sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2005/05/09 Ver 002 科目対応  by toho大森
'*  　　　　　: 2005/06/20 Ver 003 金額計算時に発注入数を加味するように修正  by toho大森
'*			  : 2011/05/09 Ver 11.5.9 「在庫数」を追加  by 高木
'*			  : 2011/05/09 Ver 11.6.23 食材サブウィンドウを開くときの引渡しデータ追加（店舗CD） by takaki
'************************************************************************
Dim xType(6,2)	'予約数量表示用
Dim xCol		'ｶｳﾝﾀ
Dim xLoopCnt	'ｶｳﾝﾀ
Dim xWeekDay	'発注曜日
Dim xColor		'ｶﾗｰ

Dim xWidth

const CON_KIGYO = 0
const CON_TENPO = 1
const CON_BUMON = 2
const CON_BASEDAY = 3
const CON_SYOKUCD = 4
const CON_SYOKUNM = 5
const CON_KIKAKU = 6
const CON_IRISU = 7
const CON_SU0 = 8
const CON_SU1 = 9
const CON_SU2 = 10
const CON_SU3 = 11
const CON_SU4 = 12
const CON_SU5 = 13
const CON_SU6 = 14
const CON_ZENSU = 15
const CON_TANKA = 16
const CON_KINGAKU = 17
const CON_GYOSYACD = 18
const CON_GYOSYANM = 19
const CON_BUNRUICD = 20
const CON_BUNRUINM = 21
const CON_TANI = 22
const CON_KAISI = 23
const CON_END = 24
const CON_RUIKEI = 25
const CON_RUIKEIKIN = 26
const CON_NOUHIN0 = 27
const CON_NOUHIN1 = 28
const CON_NOUHIN2 = 29
const CON_NOUHIN3 = 30
const CON_NOUHIN4 = 31
const CON_NOUHIN5 = 32
const CON_NOUHIN6 = 33
const CON_GYOSYOKUCD = 34

const CON_TANKTAN = 35	'単価単位(在庫単位)
const CON_HACHIRI = 36	'発注入数
const CON_HACHTAN = 37	'発注単位

'--- 在庫数追加
const CON_ZAIKOSU = 38	'--- 在庫数追加

%>

<script Language="JavaScript">
<!--

var SubWin

//ウインドウを開く・データセット
function asOpenWin(apstrMoji1,apstrMoji2,apstrMoji3,apstrMoji4,apstrMoji5,apstrMoji6,apstrMoji7,apstrMoji8,apstrMoji9)
{
	asWindowChk();

	var win_width = (screen.width - 800) / 2;
	var win_height = (screen.height - 540) / 2;

    SubWin = window.open("recipeset.asp?hdnGyotaiCD=" + apstrMoji1 + 
    "&hdnMenuCD="    + apstrMoji2 + 
    "&hdnSyokuCD="   + apstrMoji3 + 
    "&hdnSyokuMEI="  + apstrMoji4 + 
    "&hdnTankaTAN="  + apstrMoji5 + 
    "&hdnHacchuIRI=" + apstrMoji6 + 
    "&hdnHacchuTAN=" + apstrMoji7 + 
    "&hdnBaseDay="   + apstrMoji8 +
    "&hidTenpoCD="   + apstrMoji9
    ,"SubWin"
    ,"width=800,height=540,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");

	SubWin.moveTo(win_width,win_height);
}

//ウインドウを閉じる
function asWindowChk()
{
	if (SubWin==null){
		return true;
	}
	if (SubWin.closed){
		return true;
	}else{
		SubWin.close();
	}
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawKoushinOK()
{
	parent.fraKensaku.document.frmKensaku.hidWkTime.value = "<%=agstrWkTime%>";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraTitle.varPhase = "<%=agintPhase%>";
	parent.fraTitle.varBaseDay = "<%=agstrBaseDay%>";
	parent.fraTitle.varGamenFlg=true;
}

//更新前チェック
function ChkKoushin()
{	
var xRow;
var xCol;
<%	if ubound(agstrWkData,2)>0 then	%>
	for (xRow=0; xRow<<% = ubound(agstrWkData,2) %>; xRow++){
		for (xCol=0;xCol<7;xCol++){
			if (frmKoushin.elements['txtSu'+xCol][xRow].type=='text'){
		<% csIsNumeric2 "frmKoushin.elements['txtSu'+xCol][xRow]","7","1" %>
				if (frmKoushin.elements['txtSu'+xCol][xRow].value>9999999.9){
					alert("入力桁数の制限を超えています");
					frmKoushin.elements['txtSu'+xCol][xRow].focus();
					return false;
				}
				if (frmKoushin.elements['txtSu'+xCol][xRow].value<0){
					alert("発注量はマイナス入力できません");
					frmKoushin.elements['txtSu'+xCol][xRow].focus();
					return false;
				}
				if (frmKoushin.elements['txtSu'+xCol][xRow].value*frmKoushin.hidIrisu[xRow].value*frmKoushin.hidTanka[xRow].value>9999999999){
					alert("金額の入力桁数が制限を超えています");
					frmKoushin.elements['txtSu'+xCol][xRow].focus();
					return false;
				}
			}
		}
	}
<%	else	%>
	for (xCol=0;xCol<7;xCol++){
		if (frmKoushin.elements['txtSu'+xCol].type=='text'){
		<% csIsNumeric2 "frmKoushin.elements['txtSu'+xCol]","7","1" %>
			if (frmKoushin.elements['txtSu'+xCol].value>9999999.9){
				alert("入力桁数の制限を超えています");
				frmKoushin.elements['txtSu'+xCol].focus();
				return false;
			}
			if (frmKoushin.elements['txtSu'+xCol].value<0){
				alert("発注量はマイナス入力できません");
				frmKoushin.elements['txtSu'+xCol].focus();
				return false;
			}
			if (frmKoushin.elements['txtSu'+xCol].value*frmKoushin.hidIrisu.value*frmKoushin.hidTanka.value>9999999999){
				alert("金額の入力桁数が制限を超えています");
				frmKoushin.elements['txtSu'+xCol].focus();
				return false;
			}
		}
	}
<%	end if	%>
			
	return true;
}

//指定ページへ移動
function MovePage(xNum)
{
	frmKoushin.hidPageHoukou.value=1;
	frmKoushin.hidRecNum.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmKoushin.submit();
}

history.forward();	//ブラウザの戻るボタンを無効化
<%
	call csFuncIsNumeric
%>
//-->
</script>
</head>
<body onload="frmChangePage.submit();CommandRedrawKoushinOK();idStatus.innerText=''">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr><td NOWRAP align="center" valign="top">
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai"><!--データ更新フォーム-->
			<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
			<input type="hidden" name="hidKamokuCd" value="<% = aglngKamokuCd %>">

			<input type="hidden" name="selShiiresaki" value="<% = aglngGyosyaCd %>">
			<input type="hidden" name="selDaibunrui" value="<% = aglngBunruiCd %>">
			<input type="hidden" name="selHBunrui" value="<% = aglngHBunruiCd %>">
			<input type="hidden" name="hidPhase" value="<% = agintPhase %>">
			<input type="hidden" name="hidBaseDay" value="<% = agstrBaseDay %>">
			<input type="hidden" name="hidHatthuDay" value="<% = agstrHattyuDay %>">
			<input type="hidden" name="hidWkTime" value="<% = agstrWkTime %>">
			<input type="hidden" name="hidPageHoukou" value>
			<input type="hidden" name="selKensu" value="<%=agintHyojiKensu%>">
			<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
			<input type="hidden" name="hidRecCnt" value="<% = aglngRecCnt %>">
			<input type="hidden" name="hidResult" value="<% = agstrHyojiResult %>">
			<input type="hidden" name="hidZumi" value="<% = Request("hidZumi") %>">
			<input type="hidden" name="hidSearch" value="<% = agintSearch %>">
			<input type="hidden" name="rdoSort" value="<% = agintSort %>">
		<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
<%
'結果データ表示
	xWeekDay = WeekDay(agstrHattyuDay)
	
	'--- 在庫数表示/非表示で「食材名」のwidthを調整
	if agintZaikoHyouziKbn = "1" then
		xWidth = "23%"
	else
		xWidth = "28%"
	end if

	for xLoopCnt=0 to ubound(agstrWkData,2)
		for xCol=0 to 6
			select case agstrWkData(xCol+CON_NOUHIN0,xLoopCnt)
			case "-1"	'範囲外
				xType(xCol,0)="hidden"
				xType(xCol,1)="&nbsp;"
				xType(xCol,2)="DarkGray"
			case "0"	'入力不可
				xType(xCol,0)="hidden"
				select case Request("hidZumi")
				case "0","1"	'検索／発注済検索
					if agstrWkData(xCol+CON_SU0,xLoopCnt) = "0" then
						xType(xCol,1)="&nbsp;"
					else
						xType(xCol,1)=agstrWkData(xCol+CON_SU0,xLoopCnt)
					end if
				case "2"		'計算値セット ⇒ 入力不可項目にはセットしない
					xType(xCol,1)="&nbsp;"
				end select
				xType(xCol,2)="LightSteelBlue"
			case else	'入力可
				if agintPhase = "0" then	
				'週間入力
					xType(xCol,0)="text"
					xType(xCol,1)=""
					agstrWkData(xCol+CON_SU0,xLoopCnt)=afNull(agstrWkData(xCol+CON_SU0,xLoopCnt))
					if cstr(agstrWkData(xCol+CON_NOUHIN0,xLoopCnt)) = cstr(xWeekDay) then
						xType(xCol,2)=ORDER_TABLE_FIELD
					else
						xType(xCol,2)=ORDER_TABLE_FIELD
					end if
				else
					if cstr(agstrWkData(xCol+CON_NOUHIN0,xLoopCnt)) = cstr(xWeekDay) then
						xType(xCol,0)="text"
						xType(xCol,1)=""
						agstrWkData(xCol+CON_SU0,xLoopCnt)=afNull(agstrWkData(xCol+CON_SU0,xLoopCnt))
						xType(xCol,2)=ORDER_TABLE_FIELD
					else
						xType(xCol,0)="hidden"
						if agstrWkData(xCol+CON_SU0,xLoopCnt) = "0" then
							xType(xCol,1)="&nbsp;"
						else
							xType(xCol,1)=agstrWkData(xCol+CON_SU0,xLoopCnt)
						end if
						xType(xCol,2)=ORDER_TABLE_FIELD
					end if
				end if					
			end select
		next
		if agstrWkData(CON_NOUHIN0,xLoopCnt) = "-1" then
			agstrWkData(CON_ZENSU,xLoopCnt) = 0
		end if
		if agstrWkData(CON_KIKAKU,xLoopCnt) <> "" then
			agstrWkData(CON_KIKAKU,xLoopCnt) = "&nbsp;【" & agstrWkData(CON_KIKAKU,xLoopCnt) & "】"
		end if
		if xLoopCnt mod 2 = 0 then
			xColor = ORDER_TABLE_FIELD		'偶数行
		else
			xColor = PURCHASE_TABLE_SYUKKA	'奇数行
		end if

%>
		<tr height="24px" bgcolor="<%=xColor%>" onclick="window.status=hidStatus<%=xLoopCnt%>.value;">
			<td width="<%=xWidth%>" align="left"><a href="JavaScript:asOpenWin(
											'',
											'',
											'<%=agstrWkData(CON_SYOKUCD,xLoopCnt)%>',
											'<%=agstrWkData(CON_SYOKUNM,xLoopCnt)%>',
											'<%=agstrWkData(CON_TANKTAN,xLoopCnt)%>',
											'<%=agstrWkData(CON_HACHIRI,xLoopCnt)%>',
											'<%=agstrWkData(CON_HACHTAN,xLoopCnt)%>',
											'<%=agstrBaseDay%>',
											'<%=aglngTenpoCd%>');">
			<%=agstrWkData(CON_SYOKUNM,xLoopCnt) & agstrWkData(CON_KIKAKU,xLoopCnt)%></a></td>
			<td width="5%" align="right" NOWRAP><%=agstrWkData(CON_IRISU,xLoopCnt)%></td>
				<input type="hidden" name="hidIrisu" value="<%=agstrWkData(CON_IRISU,xLoopCnt)%>"></td>
			<td width="5%" align="center" NOWRAP><%=agstrWkData(CON_TANI,xLoopCnt)%></td>
			
			<% '■在庫数 %>
		<%	if agintZaikoHyouziKbn = "1" then	%>
			<td width="5%" align="right" NOWRAP><%=agstrWkData(CON_ZAIKOSU,xLoopCnt)%></td>
		<%	end if	%>
		
			<td width="5%" align="right" bgcolor="<% = xType(0,2) %>" NOWRAP><%=xType(0,1)%>
				<input type="<%=xType(0,0)%>" style="width:100%" name="txtSu0" maxlength="9" style="text-align:right" value="<%=agstrWkData(CON_SU0,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.focus();window.status=hidStatus<%=xLoopCnt%>.value;"></td>
			<td width="5%" align="right" bgcolor="<% = xType(1,2) %>" NOWRAP><%=xType(1,1)%>
				<input type="<%=xType(1,0)%>" style="width:100%" name="txtSu1" maxlength="9" style="text-align:right" value="<%=agstrWkData(CON_SU1,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.focus();window.status=hidStatus<%=xLoopCnt%>.value;"></td>
			<td width="5%" align="right" bgcolor="<% = xType(2,2) %>" NOWRAP><%=xType(2,1)%>
				<input type="<%=xType(2,0)%>" style="width:100%" name="txtSu2" maxlength="9" style="text-align:right" value="<%=agstrWkData(CON_SU2,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.focus();window.status=hidStatus<%=xLoopCnt%>.value;"></td>
			<td width="5%" align="right" bgcolor="<% = xType(3,2) %>" NOWRAP><%=xType(3,1)%>
				<input type="<%=xType(3,0)%>" style="width:100%" name="txtSu3" maxlength="9" style="text-align:right" value="<%=agstrWkData(CON_SU3,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.focus();window.status=hidStatus<%=xLoopCnt%>.value;"></td>
			<td width="5%" align="right" bgcolor="<% = xType(4,2) %>" NOWRAP><%=xType(4,1)%>
				<input type="<%=xType(4,0)%>" style="width:100%" name="txtSu4" maxlength="9" style="text-align:right" value="<%=agstrWkData(CON_SU4,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.focus();window.status=hidStatus<%=xLoopCnt%>.value;"></td>
			<td width="5%" align="right" bgcolor="<% = xType(5,2) %>" NOWRAP><%=xType(5,1)%>
				<input type="<%=xType(5,0)%>" style="width:100%" name="txtSu5" maxlength="9" style="text-align:right" value="<%=agstrWkData(CON_SU5,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.focus();window.status=hidStatus<%=xLoopCnt%>.value;"></td>
			<td width="5%" align="right" bgcolor="<% = xType(6,2) %>" NOWRAP><%=xType(6,1)%>
				<input type="<%=xType(6,0)%>" style="width:100%" name="txtSu6" maxlength="9" style="text-align:right" value="<%=agstrWkData(CON_SU6,xLoopCnt)%>" onchange="parent.fraTitle.varUpdFlg=true;" onfocus="this.focus();window.status=hidStatus<%=xLoopCnt%>.value;"></td>
			<td width="5%" align="right" NOWRAP><%=agstrWkData(CON_RUIKEI,xLoopCnt)%></td>
			<td width="5%" align="right" NOWRAP><%=agstrWkData(CON_ZENSU,xLoopCnt)%></td>
			<td width="7%" align="right" NOWRAP><%=FormatNumber(agstrWkData(CON_TANKA,xLoopCnt),2,,,-1)%>
				<input type="hidden" name="hidTanka" value="<%=agstrWkData(CON_TANKA,xLoopCnt)%>"></td>
			<td width="10%" align="right" NOWRAP><%=FormatNumber(agstrWkData(CON_KINGAKU,xLoopCnt),0,,,-1)%>
				<input type="hidden" name="hidShiireCd" value="<%=agstrWkData(CON_GYOSYACD,xLoopCnt)%>">
				<input type="hidden" name="hidSyokuzaiCd" value="<%=agstrWkData(CON_SYOKUCD,xLoopCnt)%>">
				<input type="hidden" name="hidGSyokuzaiCd" value="<%=agstrWkData(CON_GYOSYOKUCD,xLoopCnt)%>">
				<input type="hidden" name="hidStatus<%=xLoopCnt%>" value="ｺｰﾄﾞ：<%=agstrWkData(CON_SYOKUCD,xLoopCnt)%>, 分類名：<%=agstrWkData(CON_BUNRUINM,xLoopCnt)%>, 仕入先名：<%=agstrWkData(CON_GYOSYANM,xLoopCnt)%>"></td></tr>
<%
	next
%>
		</form>
		<form action="change.asp" method="post" name="frmChangePage" target="fraChangePage">
			<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
			<input type="hidden" name="hidRecCnt" value="<% = aglngRecCnt %>">
			<input type="hidden" name="hidResult" value="<% = agstrHyojiResult %>">
			<input type="hidden" name="selKensu" value="<%=agintHyojiKensu%>">
			<input type="hidden" name="hidBaseDay" value="<% = agstrBaseDay %>">
			<input type="hidden" name="hidTotalKingaku" value="<% = agstrWkData(CON_RUIKEIKIN,0) %>">
			<input type="hidden" name="hidZaikoHyouziKbnt" value="<% = agintZaikoHyouziKbn %>">
		</form>
</body>

<%
end sub
%>

<%
function afCreateWK() 
'************************************************************************
'*  関数名　　: afCreateWK() 
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2005/05/09 Ver 002 科目対応  by toho大森
'*  　　　　　: 2005/06/28 Ver 003 金額計算時に発注入数を加味するように修正⇒バグ対応  by toho大森
'*  　　　　　: 2005/07/08 Ver 004 新旧配送パターン対応  by toho大森
'*  　　　　　: 2008/11/05 Rev 8.11.5 配送ｾﾝﾀｰの配送ﾊﾟﾀｰﾝに対して店舗-配送設定がない場合、処理終了するバグ対応 by M.Iiduka
'*			  : 2011/05/10 Rev 11.5.10	在庫数を追加表示 by 高木
'************************************************************************
Dim xSql			'SQL
Dim xResult			'検索結果
Dim xRow			'ｶｳﾝﾀ
Dim xCol			'ｶｳﾝﾀ
Dim xCnt			'ｶｳﾝﾀ
Dim xWKSyokuzai()	'食材格納
Dim xWKSu()			'発注予定数量
Dim xHattyuSu()		'WK挿入用
Dim xWhere			'WHERE文
Dim xUnionWhere		'WHERE文
Dim xJoin			'発注分類JOIN
Dim xYusenNo		'優先順位
Dim	xBaseDayTo		'基点日+6日
Dim xHaisou()		'配送情報
Dim xHaisouCol
Dim xHaisouRow
Dim xTempDiff
Dim xStaCnt

Dim xTanka			'単価
Dim xIrisu			'入数

'[xHattyuSu配列変数用添字定数]
Const PCOL_SYOKUCD   = 0	'[xWKSyokuzai]企業食材CD
Const PCOL_SYOKUNM   = 1	'[xWKSyokuzai]企業食材名称
Const PCOL_BUNRUICD  = 2	'[xWKSyokuzai]大分類CD
Const PCOL_BUNRUINM  = 3	'[xWKSyokuzai]大分類名称
Const PCOL_YUSEN     = 4	'[xWKSyokuzai]優先順位
Const PCOL_GYOSYACD  = 5	'[xWKSyokuzai]仕入先CD
Const PCOL_GYOSYANM  = 6	'[xWKSyokuzai]仕入先略称
Const PCOL_KIKAKU    = 7	'[xWKSyokuzai]規格
Const PCOL_TANKA     = 8	'[xWKSyokuzai]店舗売価
Const PCOL_TANI      = 9	'[xWKSyokuzai]単位名称
Const PCOL_IRISU     = 10	'[xWKSyokuzai]発注入数
Const PCOL_KAISIDAY  = 11	'[xWKSyokuzai]取扱開始日
Const PCOL_ENDDAY    = 12	'[xWKSyokuzai]取扱終了日
Const PCOL_SU0       = 13	'[xWKSu]発注数量0(1列目)：添え字は～19まで
Const PCOL_TOURUI    = 20	'[xWKSuより計算]当週累計発注数量
Const PCOL_ZENRUI    = 21	'[xWKSu]前週累計発注数量
Const PCOL_GOUKEI    = 22	'[xWKSuより計算]発注合計額
Const PCOL_NOUHINFLG = 23	'[xWKSu]発注日0(1列目)：添え字は～29まで → 納品可否の判定フラグ
Const PCOL_GYOSYOKU  = 30	'[xWKSyokuzai]業者食材CD
Const PCOL_HAISOUKB  = 31	'[xWKSyokuzai]配送区分
Const PCOL_HAISOUCD  = 32	'[xWKSyokuzai]配送部門CD
Const PCOL_FURIGAKU  = 33	'[xWKSyokuzai]振替単価
Const PCOL_FURIKBN   = 34	'[xWKSyokuzai]振替単価適用区分
Const PCOL_HANKBN    = 35	'[xWKSyokuzai]半製品区分
Const PCOL_HANGENKA  = 36	'[xWKSyokuzai]半製品原価
Const PCOL_HONBUIRI  = 37	'[xWKSyokuzai]本部入数
Const PCOL_HAISO_PTN = 38	'[xWKSyokuzai]配送ﾊﾟﾀｰﾝCD
Const PCOL_EIGYOCD   = 39	'[xWKSyokuzai]営業所CD
'科目追加
Const PCOL_KAMOKUCD  = 40	'[aglngKamokuCd → Request("hidKamokuCd")]科目CD

Const PCOL_LAST      = 40

'[xWKSyokuzai配列変数用添字定数]
Const PCOL2_GYOKAISI = 13	'新仕入先開始日
Const PCOL2_GYOFLG   = 14	'仕入先新旧判定フラグ

On Error Resume Next

	afCreateWK = false	'初期化	
	xBaseDayTo = Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd")
	
	'DB接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit function
	end if

	'DELETE
	xSql = " DELETE FROM WH_週間発注入力2 " & _
		   " WHERE 基点日 <> '" & agstrBaseDay & "'" & _
		   "   AND SESSIONID = '" & agstrSessionID & "'" & _
		   "   AND 作成日時 = '" & agstrWkTime & "'" 
	objConn.execute xSql

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'ｴﾗｰﾁｪｯｸ
	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if
	
	'JOIN,WHERE文作成
	if aglngHBunruiCd <> "0" then
	'発注分類CDによる絞込み
'		if Len(aglngHBunruiCd)>4 then
		if left(aglngHBunruiCd,1) = "G" then
		'業態ｵｰﾀﾞﾌﾞｯｸ
			xJoin = " LEFT JOIN M_店舗 "
			xJoin =	xJoin & "   ON VM_企業店舗食材.企業CD = M_店舗.企業CD "
			xJoin =	xJoin & "  AND VM_企業店舗食材.店舗CD = M_店舗.店舗CD "
			xJoin =	xJoin & " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xJoin =	xJoin & "   ON VM_企業店舗食材.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
			xJoin =	xJoin & "  AND VM_企業店舗食材.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
'			xJoin =	xJoin & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Right(aglngHBunruiCd,4)
			xJoin =	xJoin & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & right(aglngHBunruiCd,len(aglngHBunruiCd)-1)
			xWhere = " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusenNo = "M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		else
			xJoin = " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
			xJoin =	xJoin & "   ON VM_企業店舗食材.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND VM_企業店舗食材.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xJoin =	xJoin & "  AND VM_企業店舗食材.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xJoin =	xJoin & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHBunruiCd
			xWhere = " AND M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusenNo = "M_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		end if
	else
		xYusenNo = "0"
	end if
	
	'WHERE文作成
	if aglngBunruiCd <> "NOSELECT" then
		xWhere = xWhere & " AND VM_企業店舗食材.大分類CD = " & aglngBunruiCd
	end if		
	xUnionWhere = xWhere
	
	'食材の取得(発行)
	'◆旧仕入先向け食材
	xSql = " SELECT VM_企業店舗食材.企業食材CD,企業食材名称,VM_企業店舗食材.大分類CD,大分類名称," & xYusenNo
	'配送部門向け食材で本部／店舗の場合は仕入先へ発注しない
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.仕入先CD " 
	xSql = xSql & "             ELSE 0 END) " 
	xSql = xSql & "      ELSE VM_企業店舗食材.仕入先CD END AS 仕入先CD " 
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN M_企業仕入先.仕入先略称 " 
	xSql = xSql & "             ELSE '' END) " 
	xSql = xSql & "      ELSE M_企業仕入先.仕入先略称 END AS 仕入先略称 " 

	xSql = xSql & ",VM_企業店舗食材.規格"
	xSql = xSql & ",CASE WHEN 新単価開始日 > '" & agstrBaseDay & "' THEN 店舗旧売価 ELSE 店舗新売価 END" 
	xSql = xSql & ",M_発注単位.単位名称,発注入数,取扱開始日,取扱終了日,新仕入先開始日,0,VM_企業店舗食材.業者食材CD"
	'配送部門向け食材で本部／店舗の場合は仕入先へ発注しない
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN 0 " 
	xSql = xSql & "             ELSE VM_企業店舗食材.配送区分 END) " 
	xSql = xSql & "      ELSE VM_企業店舗食材.配送区分 END AS 配送区分 " 
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN 0 " 
	xSql = xSql & "             ELSE VM_企業店舗食材.配送部門CD END) " 
	xSql = xSql & "      ELSE VM_企業店舗食材.配送部門CD END AS 配送部門CD " 
	xSql = xSql & ",CASE WHEN 新振替単価開始日 > '" & agstrBaseDay & "' THEN 振替単価 ELSE 新振替単価 END AS 振替単価 " 
	xSql = xSql & ",CASE WHEN 新振替単価開始日 > '" & agstrBaseDay & "' THEN 振替単価適用区分 ELSE 新振替単価適用区分 END AS 振替単価適用区分 " 
	xSql = xSql & ",VM_企業店舗食材.半製品区分,VM_企業店舗食材.半製品原価 "
'	xSql = xSql & ",VM_企業店舗食材.本部入数,VM_企業店舗食材.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & ",VM_企業店舗食材.本部入数 "
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN VM_企業店舗食材.本部配送ﾊﾟﾀｰﾝCD "	'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "      ELSE VM_企業店舗食材.配送ﾊﾟﾀｰﾝCD END AS 配送ﾊﾟﾀｰﾝCD " 

	xSql = xSql & " FROM VM_企業店舗食材 "
	xSql = xSql & " LEFT JOIN M_店舗仕入先選択 M_店舗仕入先選択"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_店舗仕入先選択.店舗CD"
	xSql = xSql & "   AND VM_企業店舗食材.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " LEFT JOIN M_企業仕入先 "
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.仕入先CD = M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_単位 M_発注単位"
	xSql = xSql & "    ON VM_企業店舗食材.発注単位 = M_発注単位.単位CD"
	xSql = xSql & " LEFT JOIN M_大分類 M_大分類"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD" & xJoin
	xSql = xSql & " LEFT JOIN WH_週間発注入力2"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = WH_週間発注入力2.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = WH_週間発注入力2.店舗CD"
	xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = WH_週間発注入力2.食材CD"
	xSql = xSql & "   AND WH_週間発注入力2.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND WH_週間発注入力2.作成日時 = '" & agstrWkTime & "'"


	xSql = xSql & " WHERE VM_企業店舗食材.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = " & aglngTenpoCd
	xSql = xSql & "   AND WH_週間発注入力2.食材CD IS NULL " 
	if cint(agintTenpoKbn) = 2 then
		xSql = xSql & "   AND (VM_企業店舗食材.配送区分 = 0 AND VM_企業店舗食材.配送部門CD = 0)" 
	end if
	xSql = xSql & "   AND 新仕入先開始日 > '" & agstrBaseDay & "'"
	xSql = xSql & "   AND 取扱開始日 <= '" & xBaseDayTo & "'"
	xSql = xSql & "   AND 取扱終了日 > '" & agstrBaseDay & "'" & xWhere
	if ccur(aglngGyosyaCd) <> 0 then
		xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
		xSql = xSql & "            THEN ("		'配送部門の場合は通常の仕入先への発注となる
		xSql = xSql & "              CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.仕入先CD " 
		xSql = xSql & "                   ELSE VM_企業店舗食材.配送部門CD END) " 
		xSql = xSql & "            ELSE VM_企業店舗食材.仕入先CD END = " & aglngGyosyaCd
	end if

	'◆新仕入先向け食材
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT VM_企業店舗食材.企業食材CD,企業食材名称,VM_企業店舗食材.大分類CD,大分類名称," & xYusenNo
	'配送部門向け食材で本部／店舗の場合は仕入先へ発注しない
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.新仕入先CD " 
	xSql = xSql & "             ELSE 0 END) " 
	xSql = xSql & "      ELSE VM_企業店舗食材.新仕入先CD END AS 仕入先CD " 
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN M_新企業仕入先.仕入先略称 " 
	xSql = xSql & "             ELSE '' END) " 
	xSql = xSql & "      ELSE M_新企業仕入先.仕入先略称 END AS 仕入先略称 " 

	xSql = xSql & ",VM_企業店舗食材.新規格"
	xSql = xSql & ",CASE WHEN 新新単価開始日 > '" & agstrBaseDay & "' THEN 新店舗旧売価 ELSE 新店舗新売価 END" 
	xSql = xSql & ",M_新発注単位.単位名称,新発注入数,新取扱開始日,新取扱終了日,新仕入先開始日,1,VM_企業店舗食材.新業者食材CD"
	'配送部門向け食材で本部／店舗の場合は仕入先へ発注しない
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN 0 " 
	xSql = xSql & "             ELSE VM_企業店舗食材.配送区分 END) " 
	xSql = xSql & "      ELSE VM_企業店舗食材.配送区分 END AS 配送区分 " 
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN 0 " 
	xSql = xSql & "             ELSE VM_企業店舗食材.配送部門CD END) " 
	xSql = xSql & "      ELSE VM_企業店舗食材.配送部門CD END AS 配送部門CD " 
	xSql = xSql & ",CASE WHEN 新振替単価開始日 > '" & agstrBaseDay & "' THEN 振替単価 ELSE 新振替単価 END AS 振替単価 " 
	xSql = xSql & ",CASE WHEN 新振替単価開始日 > '" & agstrBaseDay & "' THEN 振替単価適用区分 ELSE 新振替単価適用区分 END AS 振替単価適用区分 " 
	xSql = xSql & ",VM_企業店舗食材.半製品区分,VM_企業店舗食材.半製品原価 "
'	xSql = xSql & ",VM_企業店舗食材.本部入数,VM_企業店舗食材.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & ",VM_企業店舗食材.本部入数 "
	xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
	xSql = xSql & "      THEN VM_企業店舗食材.本部配送ﾊﾟﾀｰﾝCD "	'配送部門の場合は通常の仕入先への発注となる
	xSql = xSql & "      ELSE VM_企業店舗食材.新配送ﾊﾟﾀｰﾝCD END AS 配送ﾊﾟﾀｰﾝCD " 

	xSql = xSql & " FROM VM_企業店舗食材 "
	xSql = xSql & " LEFT JOIN M_店舗仕入先選択 M_新店舗仕入先選択"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_新店舗仕入先選択.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_新店舗仕入先選択.店舗CD"
	xSql = xSql & "   AND VM_企業店舗食材.新仕入先CD = M_新店舗仕入先選択.仕入先CD"
	xSql = xSql & " LEFT JOIN M_企業仕入先 M_新企業仕入先"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_新企業仕入先.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.新仕入先CD = M_新企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_単位 M_新発注単位"
	xSql = xSql & "    ON VM_企業店舗食材.新発注単位 = M_新発注単位.単位CD"
	xSql = xSql & " LEFT JOIN M_大分類 M_大分類"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD" & xJoin 
	xSql = xSql & " LEFT JOIN WH_週間発注入力2"
	xSql = xSql & "    ON VM_企業店舗食材.企業CD = WH_週間発注入力2.企業CD"
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = WH_週間発注入力2.店舗CD"
	xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = WH_週間発注入力2.食材CD"
	xSql = xSql & "   AND WH_週間発注入力2.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND WH_週間発注入力2.作成日時 = '" & agstrWkTime & "'"


	xSql = xSql & " WHERE VM_企業店舗食材.企業CD = " & aglngKigyoCd
	xSql = xSql & "   AND VM_企業店舗食材.店舗CD = " & aglngTenpoCd
	xSql = xSql & "   AND WH_週間発注入力2.食材CD IS NULL " 
	if cint(agintTenpoKbn) = 2 then
		xSql = xSql & "   AND (VM_企業店舗食材.配送区分 = 0 AND VM_企業店舗食材.配送部門CD = 0)" 
	end if
	xSql = xSql & "   AND 新仕入先開始日 <= '" & xBaseDayTo & "'"
	xSql = xSql & "   AND 新取扱開始日 <= '" & xBaseDayTo & "'"
	xSql = xSql & "   AND 新取扱終了日 > 新仕入先開始日" & xUnionWhere
	if ccur(aglngGyosyaCd) <> 0 then
		xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
		xSql = xSql & "            THEN ("		'配送部門の場合は通常の仕入先への発注となる
		xSql = xSql & "              CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.新仕入先CD " 
		xSql = xSql & "                   ELSE VM_企業店舗食材.配送部門CD END) " 
		xSql = xSql & "            ELSE VM_企業店舗食材.新仕入先CD END = " & aglngGyosyaCd
	end if

	xSql = xSql & " ORDER BY 6,1"

	'SQL実行	   
	xResult = cfMkArraySearchData(xSql,xCnt,xWKSyokuzai,false)
	select case xResult
	case SQL_DATA_NONE
	'ﾃﾞｰﾀ無し
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(19)
'☆☆☆　Satus表示　☆☆☆☆
		afCreateWK = true
		exit function
	case SQL_NG	
	'ｴﾗｰ
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(19)
'☆☆☆　Satus表示　☆☆☆☆
		call asDisplayMsg(xResult)
		exit function	
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆

		'発注予定数の取得(発行)
		xSql = " SELECT 予定数0.発注数量,予定数1.発注数量,予定数2.発注数量,予定数3.発注数量"
		xSql = xSql & ",予定数4.発注数量,予定数5.発注数量,予定数6.発注数量,前予定数.数量"
		xSql = xSql & ",VM_企業店舗食材.仕入先CD,VM_企業店舗食材.企業食材CD"
		xSql = xSql & ",予定数0.発注日,予定数1.発注日,予定数2.発注日,予定数3.発注日,予定数4.発注日,予定数5.発注日,予定数6.発注日,VM_企業店舗食材.業者食材CD"
		xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
		xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
		xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.仕入先CD " 
		xSql = xSql & "             ELSE 0 END) " 
		xSql = xSql & "      ELSE VM_企業店舗食材.仕入先CD END AS ORDER仕入先CD " 
		xSql = xSql & " FROM VM_企業店舗食材 "
		xSql = xSql & " LEFT JOIN M_店舗仕入先選択 M_店舗仕入先選択"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.仕入先CD = M_店舗仕入先選択.仕入先CD" 
		for xRow = 0 To 6
''一時			xSql = xSql & " LEFT JOIN H_発注F 予定数" & xRow
			xSql = xSql & " LEFT JOIN (SELECT H_発注F.企業CD,H_発注F.店舗CD,"
			xSql = xSql & "            H_発注F.企業食材CD,H_発注F.部門CD,H_発注F.納品日,"
			xSql = xSql & "            H_発注F.発注数量,H_発注F.発注日,"
			xSql = xSql & "            H_発注F.科目CD 指定科目CD,M_大分類.科目CD 分類科目CD "
			xSql = xSql & "           ,H_発注F.発注締ﾌﾗｸﾞ "
			xSql = xSql & "            FROM H_発注F "
			xSql = xSql & "            LEFT JOIN VM_企業店舗食材 "
			xSql = xSql & "            ON H_発注F.企業CD = VM_企業店舗食材.企業CD"
			xSql = xSql & "            AND H_発注F.店舗CD = VM_企業店舗食材.店舗CD"
			xSql = xSql & "            AND H_発注F.企業食材CD = VM_企業店舗食材.企業食材CD"
			xSql = xSql & "              LEFT JOIN M_大分類 "
			xSql = xSql & "              ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
			xSql = xSql & "              AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "            WHERE H_発注F.企業CD = " & aglngKigyoCd
			xSql = xSql & "            AND H_発注F.店舗CD = " & aglngTenpoCd 
			xSql = xSql & "   ) AS 予定数" & xRow
			xSql = xSql & "    ON VM_企業店舗食材.企業CD = 予定数" & xRow & ".企業CD"
			xSql = xSql & "   AND VM_企業店舗食材.店舗CD = 予定数" & xRow & ".店舗CD"
			xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = 予定数" & xRow & ".企業食材CD"
			xSql = xSql & "   AND 予定数" & xRow & ".部門CD = " & aglngBumonCd
			xSql = xSql & "   AND 予定数" & xRow & ".納品日 = '" & Format(DateAdd("d",xRow,agstrBaseDay),"yyyy/mm/dd") & "'" 
			'科目追加
			xSql = xSql & "   AND (予定数" & xRow & ".指定科目CD = " & aglngKamokuCd
			xSql = xSql & "   OR  (予定数" & xRow & ".指定科目CD = 0"
			xSql = xSql & "       AND 予定数" & xRow & ".分類科目CD = " & aglngKamokuCd & ")) "
			xSql = xSql & "   AND 予定数" & xRow & ".発注締ﾌﾗｸﾞ = 0 "
		next
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD,SUM(発注数量) AS 数量 "
		'科目追加
		xSql = xSql & " ,科目CD "
		xSql = xSql & " FROM H_発注F" 
		xSql = xSql & "   WHERE  納品日 BETWEEN '" & Format(DateAdd("d",-7,agstrBaseDay),"yyyy/mm/dd") & "'"  
		xSql = xSql & "   AND '" & Format(DateAdd("d",-1,agstrBaseDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD,科目CD) 前予定数"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = 前予定数.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = 前予定数.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = 前予定数.企業食材CD"
		xSql = xSql & "   AND 前予定数.部門CD = " & aglngBumonCd
		xSql = xSql & "   AND 前予定数.科目CD = " & aglngKamokuCd
		xSql = xSql & " LEFT JOIN WH_週間発注入力2"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = WH_週間発注入力2.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = WH_週間発注入力2.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = WH_週間発注入力2.食材CD"
		xSql = xSql & "   AND WH_週間発注入力2.SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND WH_週間発注入力2.作成日時 = '" & agstrWkTime & "'" & xJoin
		xSql = xSql & " WHERE VM_企業店舗食材.企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = " & aglngTenpoCd 
		xSql = xSql & "   AND WH_週間発注入力2.食材CD IS NULL "
		if cint(agintTenpoKbn) = 2 then
			xSql = xSql & "   AND (VM_企業店舗食材.配送区分 = 0 AND VM_企業店舗食材.配送部門CD = 0)" 
		end if
		xSql = xSql & "   AND 新仕入先開始日 > '" & agstrBaseDay & "'"
		xSql = xSql & "   AND 取扱開始日 <= '" & xBaseDayTo & "'"
		xSql = xSql & "   AND 取扱終了日 > '" & agstrBaseDay & "'" & xWhere
		if ccur(aglngGyosyaCd) <> 0 then
			xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
			xSql = xSql & "            THEN ("		'配送部門の場合は通常の仕入先への発注となる
			xSql = xSql & "              CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.仕入先CD " 
			xSql = xSql & "                   ELSE VM_企業店舗食材.配送部門CD END) " 
			xSql = xSql & "            ELSE VM_企業店舗食材.仕入先CD END = " & aglngGyosyaCd
		end if

		xSql = xSql & " UNION"
		xSql = xSql & " SELECT 予定数0.発注数量,予定数1.発注数量,予定数2.発注数量,予定数3.発注数量"
		xSql = xSql & ",予定数4.発注数量,予定数5.発注数量,予定数6.発注数量,前予定数.数量"
		xSql = xSql & ",VM_企業店舗食材.新仕入先CD,VM_企業店舗食材.企業食材CD"
		xSql = xSql & ",予定数0.発注日,予定数1.発注日,予定数2.発注日,予定数3.発注日,予定数4.発注日,予定数5.発注日,予定数6.発注日,VM_企業店舗食材.新業者食材CD"
		xSql = xSql & ",CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
		xSql = xSql & "      THEN ("		'配送部門の場合は通常の仕入先への発注となる
		xSql = xSql & "        CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.仕入先CD " 
		xSql = xSql & "             ELSE 0 END) " 
		xSql = xSql & "      ELSE VM_企業店舗食材.仕入先CD END AS ORDER仕入先CD " 
		xSql = xSql & " FROM VM_企業店舗食材 " 
		xSql = xSql & " LEFT JOIN M_店舗仕入先選択 M_新店舗仕入先選択"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_新店舗仕入先選択.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_新店舗仕入先選択.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.新仕入先CD = M_新店舗仕入先選択.仕入先CD"
		for xRow = 0 To 6
			xSql = xSql & " LEFT JOIN (SELECT H_発注F.企業CD,H_発注F.店舗CD,"
			xSql = xSql & "            H_発注F.企業食材CD,H_発注F.部門CD,H_発注F.納品日,"
			xSql = xSql & "            H_発注F.発注数量,H_発注F.発注日,"
			xSql = xSql & "            H_発注F.科目CD 指定科目CD,M_大分類.科目CD 分類科目CD "
			xSql = xSql & "           ,H_発注F.発注締ﾌﾗｸﾞ "
			xSql = xSql & "            FROM H_発注F "
			xSql = xSql & "            LEFT JOIN VM_企業店舗食材 "
			xSql = xSql & "            ON H_発注F.企業CD = VM_企業店舗食材.企業CD"
			xSql = xSql & "            AND H_発注F.店舗CD = VM_企業店舗食材.店舗CD"
			xSql = xSql & "            AND H_発注F.企業食材CD = VM_企業店舗食材.企業食材CD"
			xSql = xSql & "              LEFT JOIN M_大分類 "
			xSql = xSql & "              ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
			xSql = xSql & "              AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "            WHERE H_発注F.企業CD = " & aglngKigyoCd
			xSql = xSql & "            AND H_発注F.店舗CD = " & aglngTenpoCd 
			xSql = xSql & "   ) AS 予定数" & xRow
			xSql = xSql & "    ON VM_企業店舗食材.企業CD = 予定数" & xRow & ".企業CD"
			xSql = xSql & "   AND VM_企業店舗食材.店舗CD = 予定数" & xRow & ".店舗CD"
			xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = 予定数" & xRow & ".企業食材CD"
			xSql = xSql & "   AND 予定数" & xRow & ".部門CD = " & aglngBumonCd
			xSql = xSql & "   AND 予定数" & xRow & ".納品日 = '" & Format(DateAdd("d",xRow,agstrBaseDay),"yyyy/mm/dd") & "'" 
			'科目追加
			xSql = xSql & "   AND (予定数" & xRow & ".指定科目CD = " & aglngKamokuCd
			xSql = xSql & "   OR  (予定数" & xRow & ".指定科目CD = 0"
			xSql = xSql & "       AND 予定数" & xRow & ".分類科目CD = " & aglngKamokuCd & ")) "
			xSql = xSql & "   AND 予定数" & xRow & ".発注締ﾌﾗｸﾞ = 0 "
		next
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,部門CD,企業食材CD,SUM(発注数量) AS 数量 "
		'科目追加
		xSql = xSql & " ,科目CD "
		xSql = xSql & " FROM H_発注F" 
		xSql = xSql & "   WHERE  納品日 BETWEEN '" & Format(DateAdd("d",-7,agstrBaseDay),"yyyy/mm/dd") & "'"  
		xSql = xSql & "   AND '" & Format(DateAdd("d",-1,agstrBaseDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "   GROUP BY 企業CD,店舗CD,部門CD,企業食材CD,科目CD) 前予定数"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = 前予定数.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = 前予定数.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = 前予定数.企業食材CD"
		xSql = xSql & "   AND 前予定数.部門CD = " & aglngBumonCd
		'科目追加
		xSql = xSql & "   AND 前予定数.科目CD = " & aglngKamokuCd
		xSql = xSql & " LEFT JOIN WH_週間発注入力2"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = WH_週間発注入力2.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = WH_週間発注入力2.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = WH_週間発注入力2.食材CD"
		xSql = xSql & "   AND WH_週間発注入力2.SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND WH_週間発注入力2.作成日時 = '" & agstrWkTime & "'" & xJoin
		xSql = xSql & " WHERE VM_企業店舗食材.企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = " & aglngTenpoCd 
		xSql = xSql & "   AND WH_週間発注入力2.食材CD IS NULL "
		if cint(agintTenpoKbn) = 2 then
			xSql = xSql & "   AND (VM_企業店舗食材.配送区分 = 0 AND VM_企業店舗食材.配送部門CD = 0)" 
		end if
		xSql = xSql & "   AND 新仕入先開始日 <= '" & xBaseDayTo & "'"
		xSql = xSql & "   AND 新取扱開始日 <= '" & xBaseDayTo & "'"
		xSql = xSql & "   AND 新取扱終了日 > 新仕入先開始日" & xUnionWhere
		if ccur(aglngGyosyaCd) <> 0 then
			xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
			xSql = xSql & "            THEN ("		'配送部門の場合は通常の仕入先への発注となる
			xSql = xSql & "              CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.新仕入先CD " 
			xSql = xSql & "                   ELSE VM_企業店舗食材.配送部門CD END) " 
			xSql = xSql & "            ELSE VM_企業店舗食材.新仕入先CD END = " & aglngGyosyaCd
		end if
		xSql = xSql & " ORDER BY 19,10"
	
	'SQL実行	   
	xResult = cfMkArraySearchData(xSql,xCnt,xWKSu,false)
	select case xResult
	case SQL_DATA_NONE
	'ﾃﾞｰﾀ無し
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(14)
'☆☆☆　Satus表示　☆☆☆☆
		afCreateWK = true
		exit function
	case SQL_NG	
	'ｴﾗｰ
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(14)
'☆☆☆　Satus表示　☆☆☆☆
		call asDisplayMsg(xResult)
		exit function	
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	

	'◆ワークテーブル格納用配列の定義◆
	redim preserve xHattyuSu(PCOL_LAST,xCnt - 1)	'配列宣言
	for xRow = 0 to xCnt - 1
		'xWKSyokuzai配列の1列目から入数の列までxHattyuSu配列に格納
		'  企業食材CD／企業食材名称／大分類CD／大分類名称／優先順位／
		'  仕入先CD／仕入先略称／規格／店舗新売価／単位名称／発注入数
		for xCol = 0 to PCOL_IRISU
			xHattyuSu(xCol,xRow) = xWKSyokuzai(xCol,xRow)
		next

		'取扱開始・終了日
		if xWKSyokuzai(PCOL2_GYOKAISI,xRow) <> "9999/99/99" then
			if xWKSyokuzai(PCOL2_GYOFLG,xRow)="0" then	'業者新旧判定フラグ
			'0:旧仕入先
				xHattyuSu(PCOL_KAISIDAY,xRow) =  xWKSyokuzai(PCOL_KAISIDAY,xRow)
				if xWKSyokuzai(PCOL_ENDDAY,xRow) < xWKSyokuzai(PCOL2_GYOKAISI,xRow) then
					xHattyuSu(PCOL_ENDDAY,xRow) =  xWKSyokuzai(PCOL_ENDDAY,xRow)
				else
					xHattyuSu(PCOL_ENDDAY,xRow) = Format(DateAdd("d",-1,xWKSyokuzai(PCOL2_GYOKAISI,xRow)),"yyyy/mm/dd")
				end if
			else
			'1:新仕入先
				xHattyuSu(PCOL_ENDDAY,xRow) =  xWKSyokuzai(PCOL_ENDDAY,xRow)
				if xWKSyokuzai(PCOL_KAISIDAY,xRow) < xWKSyokuzai(PCOL2_GYOKAISI,xRow) then
					xHattyuSu(PCOL_KAISIDAY,xRow) =  xWKSyokuzai(PCOL2_GYOKAISI,xRow)
				else
					xHattyuSu(PCOL_KAISIDAY,xRow) =  xWKSyokuzai(PCOL_KAISIDAY,xRow)
				end if
			end if	
		else
			xHattyuSu(PCOL_ENDDAY,xRow) =  xWKSyokuzai(PCOL_ENDDAY,xRow)
			xHattyuSu(PCOL_KAISIDAY,xRow) =  xWKSyokuzai(PCOL_KAISIDAY,xRow)
		end if

		'xWKSu配列の1列目から6列目までxHattyuSu配列に格納
		for xCol = 0 to 6
			xHattyuSu(xCol+PCOL_SU0,xRow) = afZero(xWKSu(xCol,xRow))	'発注数量
			xHattyuSu(xCol+23,xRow) = xWKSu(xCol+10,xRow)				'発注日
		next
		xHattyuSu(PCOL_ZENRUI,xRow) = afZero(xWKSu(7,xRow))				'前回予定数量

		xHattyuSu(PCOL_GYOSYOKU,xRow)  = xWKSyokuzai(PCOL_IRISU+5,xRow)	'業者食材CD
		xHattyuSu(PCOL_HAISOUKB,xRow)  = xWKSyokuzai(PCOL_IRISU+6,xRow)	'配送区分
		xHattyuSu(PCOL_HAISOUCD,xRow)  = xWKSyokuzai(PCOL_IRISU+7,xRow)	'配送部門CD
		xHattyuSu(PCOL_FURIGAKU,xRow)  = xWKSyokuzai(PCOL_IRISU+8,xRow)	'振替単価
		xHattyuSu(PCOL_FURIKBN,xRow)   = xWKSyokuzai(PCOL_IRISU+9,xRow)	'振替単価適用区分
		xHattyuSu(PCOL_HANKBN,xRow)    = xWKSyokuzai(PCOL_IRISU+10,xRow)'半製品区分
		xHattyuSu(PCOL_HANGENKA,xRow)  = xWKSyokuzai(PCOL_IRISU+11,xRow)'半製品原価
		xHattyuSu(PCOL_HONBUIRI,xRow)  = xWKSyokuzai(PCOL_IRISU+12,xRow)'本部入数
		xHattyuSu(PCOL_HAISO_PTN,xRow) = xWKSyokuzai(PCOL_IRISU+13,xRow)'配送ﾊﾟﾀｰﾝCD
		'科目追加
		xHattyuSu(PCOL_KAMOKUCD,xRow)  = aglngKamokuCd					'科目CD
	next

	
	'◆配送データ取得◆
	if afGetHaisoData(xHaisou)=false then
		exit function
	end if


	xStaCnt=0
	for xRow = 0 to xCnt - 1
		'処理の経過ステータス表示
		if xCnt/8*xStaCnt<xRow then
			call csSetPGSTATUS_Bar(1)
			xStaCnt=xStaCnt+1
		end if

		'配送ﾊﾟﾀｰﾝ(配送部門CD含む)のマッチングチェック
		for xHaisouRow = 0 to ubound(xHaisou,2)
			'配送ﾊﾟﾀｰﾝが一致したﾃﾞｰﾀのみ処理
			if clng(xHaisou(10,xHaisouRow))=clng(xHattyuSu(PCOL_HAISO_PTN,xRow)) And _
			   clng(xHaisou(12,xHaisouRow))=clng(xHattyuSu(PCOL_HAISOUCD,xRow))  And _
			   (ccur(xHaisou(0,xHaisouRow))=ccur(xHattyuSu(PCOL_GYOSYACD,xRow))  or ccur(xHaisou(0,xHaisouRow))=0) then
				exit for
			end if
		next
		'見つからない場合はエラー
'		if xHaisouRow > ubound(xHaisou,2) then
'		  	objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
'			call asDisplayMsg(21)
'			exit function
'		end if
		if xHaisouRow <= ubound(xHaisou,2) then '◆◆◆Start

		'配送データから納品可否フラグ値を格納
		for xHaisouCol = 2 to 8
			'配送日の格納 ⇒ 週間発注では発注日がNOT NULLは発注締済みなのでその判断を削除
''			if xHattyuSu(xHaisouCol+21,xRow)="" or isNull(xHattyuSu(xHaisouCol+21,xRow)) then
				xHattyuSu(xHaisouCol+21,xRow) = xHaisou(xHaisouCol,xHaisouRow)
''			else
''				xHattyuSu(xHaisouCol+21,xRow) = 0	'配送不可
''			end if
		next

		'その他項目値の格納
		xHattyuSu(PCOL_EIGYOCD,xRow)   = xHaisou(1,xHaisouRow)	'営業所CD
		xHattyuSu(PCOL_HAISO_PTN,xRow) = xHaisou(10,xHaisouRow)	'配送ﾊﾟﾀｰﾝCD
		xHattyuSu(PCOL_HAISOUCD,xRow)  = xHaisou(12,xHaisouRow)	'配送部門CD

		'開始日考慮
		if agstrBaseDay < xHattyuSu(PCOL_KAISIDAY,xRow) then
			xTempDiff = DateDiff("d",agstrBaseDay,xHattyuSu(PCOL_KAISIDAY,xRow)) - 1
			for xHaisouCol = PCOL_NOUHINFLG to PCOL_NOUHINFLG + xTempDiff
				if xHaisouCol > PCOL_NOUHINFLG + 6 then Exit for
				xHattyuSu(xHaisouCol,xRow) = "-1"	'納品対象外
			next
		end if
		'終了日考慮
		if xHattyuSu(PCOL_ENDDAY,xRow) < xBaseDayTo then
			xTempDiff = DateDiff("d",xHattyuSu(PCOL_ENDDAY,xRow),xBaseDayTo) - 1
			for xHaisouCol = PCOL_NOUHINFLG + 6 to PCOL_NOUHINFLG + 6 - xTempDiff step -1
				if xHaisouCol < PCOL_NOUHINFLG then Exit for
				xHattyuSu(xHaisouCol,xRow) = "-1"	'納品対象外
			next
		end if

		'集計項目の初期化
		xHattyuSu(PCOL_GOUKEI,xRow) = 0		'発注合計額
		xHattyuSu(PCOL_TOURUI,xRow) = 0		'当週発注数量
		for xHaisouCol = 0 to 6
			'納品対象外の日の判定
			if cint(xHattyuSu(PCOL_NOUHINFLG+xHaisouCol,xRow)) = -1 then
				xHattyuSu(PCOL_SU0+xHaisouCol,xRow) = 0
			end if
			'計算値セットの際に納品対象外：0の場合、発注数量を0にする
			if Request("hidZumi") = "2" then
				if cint(xHattyuSu(PCOL_NOUHINFLG+xHaisouCol,xRow)) = 0 then
					xHattyuSu(PCOL_SU0+xHaisouCol,xRow) = 0
				end if
			end if
			'当週発注数量の積み上げ
			xHattyuSu(PCOL_TOURUI,xRow) = ccur(xHattyuSu(PCOL_SU0+xHaisouCol,xRow))+ccur(xHattyuSu(PCOL_TOURUI,xRow))
		next

		'半製品の判定
		if xHattyuSu(PCOL_HANKBN,xRow)="1" then
			xTanka = xHattyuSu(PCOL_HANGENKA,xRow)
		else
			xTanka = xHattyuSu(PCOL_TANKA,xRow)
		end if
						
		'配送部門ﾁｪｯｸ(配送部門CD<>0 AND 配送部門CD<>検索店舗CD)
		if clng(xHattyuSu(PCOL_HAISOUCD,xRow)) <> 0 _
			and clng(xHattyuSu(PCOL_HAISOUCD,xRow)) <> clng(aglngTenpoCd) then
			'振替単価計算
			select case cint(xHattyuSu(PCOL_FURIKBN,xRow))
			case 0		'UP率
				xTanka = ccur(xTanka)*(1+ccur(xHattyuSu(PCOL_FURIGAKU,xRow))/100)		
			case 1		'UP額
				xTanka = ccur(xTanka)+ccur(xHattyuSu(PCOL_FURIGAKU,xRow))		
			case else	'固定金額
				xTanka = xHattyuSu(PCOL_FURIGAKU,xRow)	'店舗単価
			end select

			xIrisu = xHattyuSu(PCOL_HONBUIRI,xRow)		'本部入数
		else
			xIrisu = xHattyuSu(PCOL_IRISU,xRow)			'発注入数
		end if

		'発注合計額の計算 → 入数追加
		xHattyuSu(PCOL_GOUKEI,xRow)=FormatNumber(ccur(xHattyuSu(PCOL_TOURUI,xRow))*ccur(xIrisu)*ccur(xTanka),0,,,0)

		'ワークデータの追加
		xSql = " INSERT INTO WH_週間発注入力2 ("
		xSql = xSql & " SESSIONID,作成日時,企業CD,店舗CD,部門CD,基点日"
		xSql = xSql & ",食材CD,食材名,規格,入数,発注量0"
		xSql = xSql & ",発注量1,発注量2,発注量3,発注量4,発注量5"
		xSql = xSql & ",発注量6,前週累計,単価,金額,仕入先CD"
		xSql = xSql & ",仕入先名,大分類CD,大分類名,優先順位,発注単位"
		xSql = xSql & ",開始日,終了日,納品日0,納品日1,納品日2"
		xSql = xSql & ",納品日3,納品日4,納品日5,納品日6,業者食材CD"
		xSql = xSql & ",営業所CD,配送部門CD,配送ﾊﾟﾀｰﾝCD"
		'科目追加
		if aglngKamokuCd <>"" then
			xSql = xSql & ",科目CD"
		end if
		xSql = xSql & ") VALUES ("
		xSql = xSql & "'"  & agstrSessionID & "','" & agstrWkTime & "'," & aglngKigyoCd
		xSql = xSql & ","  & aglngTenpoCd & "," & aglngBumonCd & ",'" & agstrBaseDay & "'"
		xSql = xSql & ",'" & xHattyuSu(PCOL_SYOKUCD,xRow) & "','"& xHattyuSu(PCOL_SYOKUNM,xRow) & "'"
		xSql = xSql & ",'" & xHattyuSu(PCOL_KIKAKU,xRow)  & "'," & xIrisu
		xSql = xSql & ","  & xHattyuSu(PCOL_SU0,xRow)     & ","  & xHattyuSu(PCOL_SU0+1,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_SU0+2,xRow)   & ","  & xHattyuSu(PCOL_SU0+3,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_SU0+4,xRow)   & ","  & xHattyuSu(PCOL_SU0+5,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_SU0+6,xRow)   & ","  & xHattyuSu(PCOL_ZENRUI,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_TANKA,xRow)   & ","  & xHattyuSu(PCOL_GOUKEI,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_GYOSYACD,xRow)    & ",'"  & xHattyuSu(PCOL_GYOSYANM,xRow)
		xSql = xSql & "'," & xHattyuSu(PCOL_BUNRUICD,xRow)    & ",'"  & xHattyuSu(PCOL_BUNRUINM,xRow)
		xSql = xSql & "'," & xHattyuSu(PCOL_YUSEN,xRow)       & ",'"  & xHattyuSu(PCOL_TANI,xRow) & "'"
		xSql = xSql & ",'" & xHattyuSu(PCOL_KAISIDAY,xRow)    & "','" & xHattyuSu(PCOL_ENDDAY,xRow) & "'"
		xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG,xRow)   & ","   & xHattyuSu(PCOL_NOUHINFLG+1,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG+2,xRow) & ","   & xHattyuSu(PCOL_NOUHINFLG+3,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG+4,xRow) & ","   & xHattyuSu(PCOL_NOUHINFLG+5,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_NOUHINFLG+6,xRow) & ",'"  & xHattyuSu(PCOL_GYOSYOKU,xRow)
		xSql = xSql & "'," & xHattyuSu(PCOL_EIGYOCD,xRow)     & ","   & xHattyuSu(PCOL_HAISOUCD,xRow)
		xSql = xSql & ","  & xHattyuSu(PCOL_HAISO_PTN,xRow)
		'科目追加
		xSql = xSql & ","  & xHattyuSu(PCOL_KAMOKUCD,xRow) & ")"
	
		objConn.execute xSql
		'ｴﾗｰﾁｪｯｸ
		if err<>0 then
			call asDisplayMsg(SQL_NG)
			exit function
		end if
		
		end if '◆◆◆End
	next
	
	'--- 在庫数を表示する設定の場合、在庫数をｾｯﾄ
	if agintZaikoHyouziKbn = "1" then
		xSql = ""
		xSql = xSql & " update WK_週間発注入力2"
		xSql = xSql & " set WK_週間発注入力2.在庫数 = isNull(G_在庫F.現在庫数, 0)"
		xSql = xSql & " from ( select * from WH_週間発注入力2"
		xSql = xSql &		 " where WH_週間発注入力2.SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql &		   " AND WH_週間発注入力2.作成日時 = '" & agstrWkTime & "'"
		xSql = xSql &		   " AND WH_週間発注入力2.基点日 = '" & agstrBaseDay & "'"
		xSql = xSql &		") WK_週間発注入力2"
		xSql = xSql & " left join G_在庫F"
		xSql = xSql &	  " ON WK_週間発注入力2.企業CD = G_在庫F.企業CD"
		xSql = xSql &  " AND WK_週間発注入力2.店舗CD = G_在庫F.店舗CD"
		xSql = xSql &  " AND WK_週間発注入力2.部門CD = G_在庫F.部門CD"
		xSql = xSql &  " AND WK_週間発注入力2.食材CD = G_在庫F.企業食材CD"
		
		objConn.execute xSql

		'ｴﾗｰﾁｪｯｸ
		if err<>0 then
			call asDisplayMsg(SQL_NG)
			exit function
		end if
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	for xRow=xStaCnt to 7
		call csSetPGSTATUS_Bar(1)
	next
'☆☆☆　Satus表示　☆☆☆☆

	call cfCloseDatabase
	
	afCreateWK=true
	
end function
%>

<%
function afGetHaisoData(xHaisou())
'************************************************************************
'*  関数名　　: afGetHaisoData() 
'*  版数　　　: 001
'*  機能概要　: 配送情報を取得
'*  引数　　　: xHaisou :配送情報
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2008/11/05 Rev 8.11.5 配送ｾﾝﾀｰの配送ﾊﾟﾀｰﾝに対して店舗-配送設定がない場合、処理終了するバグ対応 by M.Iiduka
'*			  : Rev 11.5.10	配送パターン取得もれを修正(SQL) by takaki
'************************************************************************
Dim xSql				'SQL
Dim xBWeekDay			'基点曜日
Dim xHWeekDay			'発注曜日
Dim xWk_Haisou()		'配送部門配列
Dim xWk_Haisou2()		'仕入先配列
Dim xCalender()			'仕入先ｶﾚﾝﾀﾞ
Dim xTempCalender()		'仕入先ｶﾚﾝﾀﾞ
Dim xIdx				'ｶｳﾝﾀ
Dim xRow				'ｶｳﾝﾀ
Dim xCol				'ｶｳﾝﾀ
Dim xShimeTime			'締時間
Dim xKirikaeTime		'発注日切替時間
Dim xNow				'現在日(発注日切り替え時間考慮済み)
Dim xTime				'現在時刻(発注日切り替え時間考慮済み)
Dim xTemp				'Temp
Dim xTempCol			'Temp
Dim xTempDay			'Temp
Dim xHBDaySpan			'発注日から基点日までの間隔
Dim xDaySpan			'基点日からの間隔(ｶｳﾝﾀ)
Dim xBaseDayTo			'基点日+6日
Dim xTempSpan			'日付間隔		

Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
Dim xWkNohinDay			'納品日
Dim xChkTime			'発注締時間(発注日込)
Dim xNowTime			'ｼｽﾃﾑ日付
Dim xWeekDay			'発注曜日
Dim xNohinKbn			'当日納品区分

Dim xCnt				'ﾊﾟﾀｰﾝ件数

Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ

Dim xExitFlg            '処理中断ﾌﾗｸﾞ(1：処理を抜ける)

'配列の列添え字用定数
Const PCOL_GYOSYA    = 0	'仕入先CD
Const PCOL_EIGYO     = 1	'営業所CD
Const PCOL_NOUHIN1   = 2	'納品日1
Const PCOL_NOUHIN2   = 3	'納品日2
Const PCOL_NOUHIN3   = 4	'納品日3
Const PCOL_NOUHIN4   = 5	'納品日4
Const PCOL_NOUHIN5   = 6	'納品日5
Const PCOL_NOUHIN6   = 7	'納品日6
Const PCOL_NOUHIN7   = 8	'納品日7
Const PCOL_SHIME     = 9	'発注締時間

Const PCOL_HAIPTNCD  = 10	'配送ﾊﾟﾀｰﾝCD
Const PCOL_TOUNOUKBN = 11	'当日納品区分
Const PCOL_HAISOUCD  = 12	'配送部門CD

Const PCOL_LAST      = 12

On Error Resume Next

	afGetHaisoData = false
	
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xStr,xKirikaeTime,false)
	case SQL_DATA_NONE,SQL_NG
	'ｴﾗｰ
		call asDisplayMsg(99)
		exit function
	end select
	'現在日設定
	if cstr(xKirikaeTime) >= cstr(mid(agstrWkTime,12,5)) then
	'ｼｽﾃﾑ日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + int(left(mid(agstrWkTime,12,5),2)),2)
		xTime = xTemp & right(mid(agstrWkTime,12,5),3)
		xNow = left(dateadd("d",-1,agstrWkTime),10) 
	else
	'ｼｽﾃﾑ日付
		xTime = mid(agstrWkTime,12,5)
		xNow = left(agstrWkTime,10) 
	end if

	xCnt = 0	'ﾊﾟﾀｰﾝ件数

	'配送部門(配送ﾊﾟﾀｰﾝ取得)
	if cstr(aglngGyosyaCd)="0" or cstr(agstrHaisoKbn) = "1" then
		xStr = ""
		xStr = xStr & "SELECT 配送部門CD"
		xStr = xStr & "     , 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "     , COUNT(当日納品区分)"
		xStr = xStr & "     , MAX(当日納品区分)"
		xStr = xStr & "     , 店舗名称"
		xStr = xStr & "  FROM (SELECT M_配送ﾊﾟﾀｰﾝ.配送部門CD"
		xStr = xStr & "             , M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "             , 当日納品区分"
		xStr = xStr & "             , M_店舗.店舗名称"
		xStr = xStr & "          FROM M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & "         INNER JOIN"
		xStr = xStr & "               (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 配送ﾊﾟﾀｰﾝCD<>0 AND 当日納品区分 = 0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "            ON M_配送ﾊﾟﾀｰﾝ.企業CD = M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "           AND M_配送ﾊﾟﾀｰﾝ.配送部門CD = M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & "           AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD =  M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "          LEFT JOIN"
		xStr = xStr & "               M_店舗"
		xStr = xStr & "            ON M_配送ﾊﾟﾀｰﾝ.企業CD = M_店舗.企業CD"
		xStr = xStr & "           AND M_配送ﾊﾟﾀｰﾝ.配送部門CD = M_店舗.店舗CD"
		xStr = xStr & "         WHERE M_配送ﾊﾟﾀｰﾝ.企業CD = " & aglngKigyoCd
		xStr = xStr & "           "
		if aglngGyosyaCd<>"0" then
			xStr = xStr & "           AND M_配送ﾊﾟﾀｰﾝ.配送部門CD = " & aglngGyosyaCd
		end if
		xStr = xStr & "         UNION "
		xStr = xStr & "        SELECT M_店舗.店舗CD 配送部門CD"
		xStr = xStr & "             , M_配送ﾊﾟﾀｰﾝ設定.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "             , 当日納品区分"
		xStr = xStr & "             , M_店舗.店舗名称"
		xStr = xStr & "          FROM M_店舗"
		xStr = xStr & "         INNER JOIN"
		xStr = xStr & "               (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 配送ﾊﾟﾀｰﾝCD=0 AND 当日納品区分 = 0) M_配送ﾊﾟﾀｰﾝ設定"
		xStr = xStr & "            ON M_店舗.企業CD = M_配送ﾊﾟﾀｰﾝ設定.企業CD"
		xStr = xStr & "           AND M_店舗.店舗CD = M_配送ﾊﾟﾀｰﾝ設定.配送部門CD"
		xStr = xStr & "         WHERE M_店舗.企業CD = " & aglngKigyoCd
		xStr = xStr & "           AND M_店舗.店舗区分 = 2"
		if aglngGyosyaCd<>"0" then
			xStr = xStr & "           AND M_店舗.店舗CD=" & aglngGyosyaCd 
		end if
		xStr = xStr & "       ) TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 配送部門CD,配送ﾊﾟﾀｰﾝCD,店舗名称"
		xStr = xStr & " ORDER BY 1,2"

		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				xChkTime=""
				xNohinKbn=xHaisoPtn(3,xRowPtn)
				xExitFlg = 0

				'店舗-配送設定されている配送ｾﾝﾀｰの配送ﾊﾟﾀｰﾝ取得
				xSql = "SELECT 0 AS 仕入先CD,0 AS 営業所CD "
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日1,TBL_地区配送.納品日1),TBL_企業配送.納品日1),0) 納品日1"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日2,TBL_地区配送.納品日2),TBL_企業配送.納品日2),0) 納品日2"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日3,TBL_地区配送.納品日3),TBL_企業配送.納品日3),0) 納品日3"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日4,TBL_地区配送.納品日4),TBL_企業配送.納品日4),0) 納品日4"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日5,TBL_地区配送.納品日5),TBL_企業配送.納品日5),0) 納品日5"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日6,TBL_地区配送.納品日6),TBL_企業配送.納品日6),0) 納品日6"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.納品日7,TBL_地区配送.納品日7),TBL_企業配送.納品日7),0) 納品日7"
				xSql = xSql & ",NULL AS 発注締時間,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_地区配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
				xSql = xSql & ",M_配送店舗設定.配送部門CD "
				xSql = xSql & " FROM (SELECT 企業CD,店舗CD,配送部門CD FROM M_配送店舗設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd 
				if xHaisoPtn(0,xRowPtn)<>"" then
					xSql = xSql & " AND 配送部門CD=" & xHaisoPtn(0,xRowPtn) 
				end if
				xSql = xSql & "       UNION SELECT 企業CD,店舗CD,配送部門CD FROM VM_企業店舗食材 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd 
				if xHaisoPtn(0,xRowPtn)<>"" then
					xSql = xSql & " AND 配送部門CD=" & xHaisoPtn(0,xRowPtn) 
				else
					xSql = xSql & " AND 配送部門CD<>0"
				end if
				xSql = xSql & ") M_配送店舗設定"
				xSql = xSql & " LEFT JOIN M_店舗"
				xSql = xSql & "        ON M_配送店舗設定.企業CD=M_店舗.企業CD"
				xSql = xSql & "       AND M_配送店舗設定.配送部門CD=M_店舗.店舗CD"
				xSql = xSql & " LEFT JOIN (SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 地区CD=0 AND 店舗CD=0"
				if xNohinKbn<>"" then
					xSql = xSql & " AND 当日納品区分=" & xNohinKbn
				end if
				xSql = xSql & "            UNION SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 地区CD=" & aglngChikuCd 
				if xNohinKbn<>"" then
					xSql = xSql & " AND 当日納品区分=" & xNohinKbn
				end if
				xSql = xSql & "            UNION SELECT 企業CD,配送部門CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
				if xNohinKbn<>"" then
					xSql = xSql & " AND 当日納品区分=" & xNohinKbn
				end if
				xSql = xSql & ") TBL_配送"
				xSql = xSql & "        ON M_店舗.企業CD=TBL_配送.企業CD"
				xSql = xSql & "       AND M_店舗.店舗CD=TBL_配送.配送部門CD"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 地区CD=0 AND 店舗CD=0"
				if xNohinKbn<>"" then
					xSql = xSql & " AND 当日納品区分=" & xNohinKbn
				end if
				xSql = xSql & ") TBL_企業配送"
				xSql = xSql & "        ON TBL_配送.企業CD=TBL_企業配送.企業CD"
				xSql = xSql & "       AND TBL_配送.配送部門CD=TBL_企業配送.配送部門CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & "       AND TBL_配送.当日納品区分=TBL_企業配送.当日納品区分"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 地区CD=" & aglngChikuCd
				if xNohinKbn<>"" then
					xSql = xSql & " AND 当日納品区分=" & xNohinKbn
				end if
				xSql = xSql & ") TBL_地区配送"
				xSql = xSql & "        ON TBL_配送.企業CD=TBL_地区配送.企業CD"
				xSql = xSql & "       AND TBL_配送.配送部門CD=TBL_地区配送.配送部門CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_地区配送.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & "       AND TBL_配送.当日納品区分=TBL_地区配送.当日納品区分"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
				if xNohinKbn<>"" then
					xSql = xSql & " AND 当日納品区分=" & xNohinKbn
				end if
				xSql = xSql & ") TBL_店舗配送"
				xSql = xSql & "        ON TBL_配送.企業CD=TBL_店舗配送.企業CD"
				xSql = xSql & "       AND TBL_配送.配送部門CD=TBL_店舗配送.配送部門CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & "       AND TBL_配送.当日納品区分=TBL_店舗配送.当日納品区分"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_配送ﾊﾟﾀｰﾝ WHERE 企業CD=" & aglngKigyoCd 
				xSql = xSql & ") M_配送ﾊﾟﾀｰﾝ"
				xSql = xSql & "        ON TBL_配送.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
				xSql = xSql & "       AND TBL_配送.配送部門CD=M_配送ﾊﾟﾀｰﾝ.配送部門CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & " WHERE M_配送店舗設定.企業CD = " & aglngKigyoCd 
				xSql = xSql & "   AND M_配送店舗設定.店舗CD = " & aglngTenpoCd 
				if xHaisoPtn(1,xRowPtn)<>"" then
					xSql = xSql & " AND IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)=" & xHaisoPtn(1,xRowPtn)
				end if

				select case cfMkArraySearchData(xSql,xTemp,xWk_Haisou,false)
				case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					'call asDisplayMsg(20)
					'exit function
					xExitFlg = 1
				case SQL_NG
				'ｴﾗｰ
					call asDisplayMsg(99)
					exit function
				end select
				
				if xExitFlg = 0 then '◆◆◆Start

				xBaseDayTo = Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd")
				xBWeekDay = Weekday(agstrBaseDay)		'基点曜日
				xHWeekDay = WeekDay(agstrHattyuDay)		'発注曜日
	
				'xHaisouが未定義か判定：未定義は↑のSQLレコード数分確保
				if isnumeric(ubound(xHaisou,2)) = false then
					ReDim xHaisou(PCOL_LAST,ubound(xWk_Haisou,2))
				else				  '定義済は現状の配列行数 + 1にSQLレコード数を加算し確保
					ReDim preserve xHaisou(PCOL_LAST,(ubound(xHaisou,2) + 1) + ubound(xWk_Haisou,2))
				end if

				'配送部門単位でﾙｰﾌﾟ
				for xRow = 0 to ubound(xWk_Haisou,2)
					'初期値設定(標準配送)
					xHaisou(PCOL_GYOSYA,xCnt)    = xWk_Haisou(PCOL_GYOSYA,xRow)		'仕入先CD
					xHaisou(PCOL_EIGYO,xCnt)     = xWk_Haisou(PCOL_EIGYO,xRow)		'営業所CD
					xHaisou(PCOL_HAIPTNCD,xCnt)  = xWk_Haisou(PCOL_HAIPTNCD,xRow)	'配送ﾊﾟﾀｰﾝCD
					xHaisou(PCOL_TOUNOUKBN,xCnt) = xWk_Haisou(PCOL_TOUNOUKBN,xRow)	'当日納品区分
					xHaisou(PCOL_HAISOUCD,xCnt)  = xWk_Haisou(PCOL_HAISOUCD,xRow)	'配送部門CD

					'納品日
					for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
						xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						if xWk_Haisou(xCol,xRow) = "" or isNull(xWk_Haisou(xCol,xRow)) then 
							xTemp = xCol - 2
							if xTemp < 1 then 
								xTemp = xTemp + 7
							end if
						else
							xTemp = xWk_Haisou(xCol,xRow)
						end if
						xTempCol = xCol - (xBWeekDay - 1) 
						if xTempCol < PCOL_NOUHIN1 then
							xTempCol = xTempCol + 7
						end if
						xHaisou(xTempCol,xCnt) = xTemp					'納品日
					next

					for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
						xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						if cint(xHBDaySpan) > 7 then
							if cint(xHaisou(xCol,xCnt)) > 0 then
								xHaisou(xCol,xCnt) = cint(xHaisou(xCol,xCnt)) + 10
							end if
						end if
					next

					'①休日の設定
					for xDaySpan = 0 to 6
						xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						'配送部門カレンダから該当データ抽出
						xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
						xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
						xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
						xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
						xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
						xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
						xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
						xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
						if clng(xHaisou(PCOL_TOUNOUKBN,xCnt)) = 1 then
							xSql = xSql & " AND 発注日=''"	'休日区分ON
						end if
						xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"

						select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
						case SQL_SUCCESS
							if cstr(xCalender(0,0)) = "0" then	'休日区分が0：休日は納品なし
								xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
							end if
						case SQL_NG
						'ｴﾗｰ
							call asDisplayMsg(99)
							exit function
						end select
					next

					'②納品日の一時取消(納品日の変更対応)
					for xDaySpan = 0 to 6
						xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						'配送部門カレンダから例外納品日を調べる
						xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
						xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
						xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
						xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
						xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
						xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
						xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
						xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
						xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"

						select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
						case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
							xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
							xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
							xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
							xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
							xSql = xSql & "   AND 納品日 = '" & xCalender(2,0) & "'"
							xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
							xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
							xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
							xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"

							select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
							case SQL_SUCCESS
								if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
								'ｶﾚﾝﾀﾞの採用				   
									'配送追加
									if xCalender(3,0) <> xCalender(2,0) then '当日発注でない
										xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
									end if
								end if
							case SQL_NG
							'ｴﾗｰ
								call asDisplayMsg(99)
								exit function
							end select
						case SQL_NG
						'ｴﾗｰ
							call asDisplayMsg(99)
							exit function
						end select
					next

					'③休日の設定(臨時配送設定)
					for xDaySpan = 0 to 6
						xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						'配送部門カレンダから例外納品日を調べる
						xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
						xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
						xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
						xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
						xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
						xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
						xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
						xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
						xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"

						select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
						case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
							xSql = " SELECT CASE WHEN 発注日='' THEN '0' ELSE '1' END 休日区分 "
							xSql = xSql & " ,納品日,納品日 AS 日付,発注日 FROM M_配送ｶﾚﾝﾀﾞ "
							xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
							xSql = xSql & "   AND 配送部門CD = " & xWk_Haisou(PCOL_HAISOUCD,xRow)
							xSql = xSql & "   AND 納品日 = '" & xCalender(2,0) & "'"
							xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
							xSql = xSql & "   AND (地区CD = " & aglngChikuCd & " OR 地区CD = 0)"
							xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
							xSql = xSql & " ORDER BY 店舗CD DESC,地区CD DESC,配送ﾊﾟﾀｰﾝCD"

							select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
							case SQL_SUCCESS
								if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
								'ｶﾚﾝﾀﾞの採用				   
									'配送追加
									if xCalender(3,0) >= agstrHattyuDay AND xCalender(3,0) <> xCalender(2,0) then 'まだ発注日が過ぎていない　&　当日発注でない
										xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = WeekDay(xCalender(3,0))
										if xHBDaySpan > 7 then
											xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) + 10
										end if
									end if
								end if
							case SQL_NG
							'ｴﾗｰ
								call asDisplayMsg(99)
								exit function
							end select
						case SQL_NG
						'ｴﾗｰ
							call asDisplayMsg(99)
							exit function
						end select
					next
							
					xDaySpan = DateDiff("d",agstrBaseDay,agstrHattyuDay)
					'日付<=発注日は入力不可("0")にする
					xTemp = PCOL_NOUHIN7-(6-xDaySpan)
					if xTemp > PCOL_NOUHIN7 then
						xTemp = PCOL_NOUHIN7
					end if
					for xCol = PCOL_NOUHIN1 to xTemp
						xHaisou(xCol,xCnt) = "0"
					next
					for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
						if cint(xHaisou(xCol,xCnt)) > 0 and cint(xHaisou(xCol,xCnt)) < 8 then
							xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
							xDaySpan = cint(WeekDay(xTempDay))-cint(xHaisou(xCol,xCnt))
							if xDaySpan < 0 then
								xDaySpan = xDaySpan + 7
							end if
							xTempDay = Format(DateAdd("d",-1*xDaySpan,xTempDay),"yyyy/mm/dd")
							if agstrHattyuDay > xTempDay then
								xHaisou(xCol,xCnt) = "0"
							end if
						end if
					next
					
					if xNow = agstrHattyuDay then
						'発注締時間の取得
						if cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,_ 
											xWk_Haisou(PCOL_HAISOUCD,xRow),agstrHattyuDay,_
											xNohinKbn,xWk_Haisou(PCOL_HAIPTNCD,xRow),xShimeTime) = false then
							exit function
						end if

						'締時刻(切替時間考慮)
						if cstr(xKirikaeTime) >= cstr(xShimeTime) then
							xTemp = 24 + int(left(xShimeTime,2)) 
							xShimeTime = xTemp & right(xShimeTime,3)
						end if
						'締時間を過ぎている
						if xTime >= xShimeTime then
							for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN1 + 6
								if cint(xHaisou(xCol,xCnt)) = cint(xHWeekDay) then
									xHaisou(xCol,xCnt) = "0"
								end if
							next
						end if
					end if

					xCnt = xCnt + 1		'ﾊﾟﾀｰﾝ件数
				next
				
			end if '◆◆◆End↑
			
			next
		end select
	end if

	'仕入先(配送ﾊﾟﾀｰﾝ取得)
	if cstr(aglngGyosyaCd)="0" or cstr(agstrHaisoKbn) = "0" then
		xStr = "SELECT 仕入先CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),仕入先略称,営業所CD"
		xStr = xStr & " FROM (SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称"
		xStr = xStr & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
		xStr = xStr & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
		xStr = xStr & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd 
		if cstr(aglngGyosyaCd)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & aglngGyosyaCd
		end if
		xStr = xStr & ") M_店舗仕入先選択"
		xStr = xStr & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & aglngKigyoCd 
		if cstr(aglngGyosyaCd)<>"0" then
			xStr = xStr & " AND 仕入先CD=" & aglngGyosyaCd
		end if
		xStr = xStr & ") M_企業仕入先"
		xStr = xStr & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
		xStr = xStr & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_仕入先営業所設定"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
		
	'--- ▼ Sql修正（週間発注入力(ghf110)に合わせる） edit by takaki
''		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & aglngKigyoCd
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分"
		xStr = xStr &			 " FROM (SELECT TMP_基本.企業CD, TMP_基本.仕入先CD, IsNull(M_配送基本.当日納品区分,0) 当日納品区分, IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr &				   " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
		xStr = xStr &						" ) TMP_基本"
		xStr = xStr &				   " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分"
		xStr = xStr &							  " FROM M_配送基本 WHERE 企業CD = " & aglngKigyoCd & " AND 当日納品区分 = 0 AND 配送ﾊﾟﾀｰﾝCD = 0"
		xStr = xStr &							 " ) M_配送基本 "
		xStr = xStr &						  " ON TMP_基本.企業CD = M_配送基本.企業CD"
		xStr = xStr &						 " AND TMP_基本.仕入先CD = M_配送基本.仕入先CD"
		xStr = xStr &					   " UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分"
		xStr = xStr &							   " FROM M_配送基本 WHERE 企業CD = " & aglngKigyoCd & " AND 当日納品区分 = 0 AND 配送ﾊﾟﾀｰﾝCD <> 0"
		xStr = xStr &				  " ) M_配送基本"
		xStr = xStr &			" WHERE 企業CD = " & aglngKigyoCd & " AND 当日納品区分 = 0"
	'--- ▲ ---
			
		xStr = xStr & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本地区"
		xStr = xStr & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_仕入先営業所設定"
		xStr = xStr & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
		xStr = xStr & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
		xStr = xStr & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
		xStr = xStr & "                  WHERE M_配送基本地区.企業CD=" & aglngKigyoCd 
		xStr = xStr & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
		xStr = xStr & ") M_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_配送ﾊﾟﾀｰﾝ.仕入先CD"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & aglngKigyoCd
		xStr = xStr & ") TBL_企業配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_企業配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_企業配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_企業配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & aglngKigyoCd
		xStr = xStr & ") TBL_営業所配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_営業所配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_営業所配送.仕入先CD"
		xStr = xStr & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_営業所配送.当日納品区分"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
		xStr = xStr & ") TBL_店舗配送"
		xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_店舗配送.企業CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_店舗配送.仕入先CD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_店舗配送.当日納品区分"
		xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
		xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
		xStr = xStr & " GROUP BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD"
		xStr = xStr & " ORDER BY 仕入先CD,配送ﾊﾟﾀｰﾝCD"

		Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS
			for xRowPtn=0 to ubound(xHaisoPtn,2)
				xChkTime=""
				xNohinKbn=xHaisoPtn(3,xRowPtn)

				'仕入先の配送ﾊﾟﾀｰﾝ取得
				xSql = "SELECT M_企業仕入先.仕入先CD,IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
				xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1) 納品日1"
				xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2) 納品日2"
				xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3) 納品日3"
				xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4) 納品日4"
				xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5) 納品日5"
				xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6) 納品日6"
				xSql = xSql & ",IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7) 納品日7"
				xSql = xSql & ",M_企業仕入先.発注締時間,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
				xSql = xSql & ",0 AS 配送部門CD "
				xSql = xSql & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd 
				if xHaisoPtn(0,xRowPtn) <> "0" then
					xSql = xSql & " AND 仕入先CD=" & xHaisoPtn(0,xRowPtn)
				end if
				xSql = xSql & ") M_店舗仕入先選択"
				xSql = xSql & " INNER JOIN (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & aglngKigyoCd 
				if xHaisoPtn(0,xRowPtn) <> "0" then
					xSql = xSql & " AND 仕入先CD=" & xHaisoPtn(0,xRowPtn)
				end if
				xSql = xSql & ") M_企業仕入先"
				xSql = xSql & "         ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
				xSql = xSql & "        AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_仕入先営業所設定"
				xSql = xSql & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
				xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
				xSql = xSql & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"

		'--- ▼ Sql修正（週間発注入力(ghf110)に合わせる） edit by takaki
''				xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & aglngKigyoCd
''				xSql = xSql & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本地区"
				
				xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & aglngKigyoCd & " AND 配送ﾊﾟﾀｰﾝCD=" & xHaisoPtn(1,xRowPtn)
				xSql = xSql & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD "
				xSql = xSql & "                  FROM (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & aglngKigyoCd & " AND 配送ﾊﾟﾀｰﾝCD=" & xHaisoPtn(1,xRowPtn) & ") M_配送基本地区"

				xSql = xSql & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd & ") M_仕入先営業所設定"
				xSql = xSql & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
				xSql = xSql & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
				xSql = xSql & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
				xSql = xSql & "                  WHERE M_配送基本地区.企業CD=" & aglngKigyoCd 

''				xSql = xSql & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
				xSql = xSql & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD FROM M_配送基本店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd  & " AND 配送ﾊﾟﾀｰﾝCD=" & xHaisoPtn(1,xRowPtn)
		'--- ▲ ---

				xSql = xSql & ") TBL_配送"
				xSql = xSql & "        ON M_店舗仕入先選択.企業CD=TBL_配送.企業CD"
				xSql = xSql & "       AND M_店舗仕入先選択.仕入先CD=TBL_配送.仕入先CD"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_配送基本 WHERE 企業CD=" & aglngKigyoCd
				xSql = xSql & ") TBL_企業配送"
				xSql = xSql & "        ON TBL_配送.企業CD=TBL_企業配送.企業CD"
				xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_企業配送.仕入先CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & aglngKigyoCd
				xSql = xSql & ") TBL_営業所配送"
				xSql = xSql & "        ON TBL_配送.企業CD=TBL_営業所配送.企業CD"
				xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_営業所配送.仕入先CD"
				xSql = xSql & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
				xSql = xSql & ") TBL_店舗配送"
				xSql = xSql & "        ON TBL_配送.企業CD=TBL_店舗配送.企業CD"
				xSql = xSql & "       AND TBL_配送.仕入先CD=TBL_店舗配送.仕入先CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & " LEFT JOIN "
				xSql = xSql & " (SELECT * FROM M_仕入先配送ﾊﾟﾀｰﾝ WHERE 企業CD=" & aglngKigyoCd 
				xSql = xSql & ") M_仕入先配送ﾊﾟﾀｰﾝ"
				xSql = xSql & "        ON TBL_配送.企業CD=M_仕入先配送ﾊﾟﾀｰﾝ.企業CD"
				xSql = xSql & "       AND TBL_配送.仕入先CD=M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD"
				xSql = xSql & "       AND TBL_配送.配送ﾊﾟﾀｰﾝCD=M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD"
				xSql = xSql & " WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
				if xHaisoPtn(5,xRowPtn)<>"" then
					xSql = xSql & " AND IsNull(M_仕入先営業所設定.営業所CD,0)=" & xHaisoPtn(5,xRowPtn)
				end if
				if xHaisoPtn(1,xRowPtn)<>"" then
					xSql = xSql & " AND IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)=" & xNohinKbn
				end if
				xSql = xSql & " GROUP BY M_企業仕入先.仕入先CD,IsNull(M_仕入先営業所設定.営業所CD,0)"
				xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日1,TBL_営業所配送.納品日1),TBL_企業配送.納品日1)"
				xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日2,TBL_営業所配送.納品日2),TBL_企業配送.納品日2)"
				xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日3,TBL_営業所配送.納品日3),TBL_企業配送.納品日3)"
				xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日4,TBL_営業所配送.納品日4),TBL_企業配送.納品日4)"
				xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日5,TBL_営業所配送.納品日5),TBL_企業配送.納品日5)"
				xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日6,TBL_営業所配送.納品日6),TBL_企業配送.納品日6)"
				xSql = xSql & "         ,IsNull(IsNull(TBL_店舗配送.納品日7,TBL_営業所配送.納品日7),TBL_企業配送.納品日7)"
				xSql = xSql & "         ,M_企業仕入先.発注締時間,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0)"
				xSql = xSql & "         ,IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0)"
				xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"
				xSql = xSql & "	        ,IsNull(TBL_配送.配送ﾊﾟﾀｰﾝCD,0),IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) DESC"

				select case cfMkArraySearchData(xSql,xTemp,xWk_Haisou2,false)
				case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し
					call asDisplayMsg(20)
					exit function
				case SQL_NG
				'ｴﾗｰ
					call asDisplayMsg(99)
					exit function
				end select

				xBaseDayTo = Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd")
				xBWeekDay = Weekday(agstrBaseDay)		'基点曜日
				xHWeekDay = WeekDay(agstrHattyuDay)		'発注曜日

				'xHaisouが未定義か判定：未定義は↑のSQLレコード数分確保
				if isnumeric(ubound(xHaisou,2)) = false then
					ReDim xHaisou(PCOL_LAST,ubound(xWk_Haisou2,2))
				else				  '定義済は現状の配列行数 + 1にSQLレコード数を加算し確保
					ReDim preserve xHaisou(PCOL_LAST,(ubound(xHaisou,2) + 1) + ubound(xWk_Haisou2,2))
				end if

				'仕入先単位でﾙｰﾌﾟ
				for xRow = 0 to ubound(xWk_Haisou2,2)
					'初期値設定(標準配送)
					xHaisou(PCOL_GYOSYA,xCnt)    = xWk_Haisou2(PCOL_GYOSYA,xRow)	'仕入先CD
					xHaisou(PCOL_EIGYO,xCnt)     = xWk_Haisou2(PCOL_EIGYO,xRow)		'営業所CD
					xHaisou(PCOL_HAIPTNCD,xCnt)  = xWk_Haisou2(PCOL_HAIPTNCD,xRow)	'配送ﾊﾟﾀｰﾝCD
					xHaisou(PCOL_TOUNOUKBN,xCnt) = xWk_Haisou2(PCOL_TOUNOUKBN,xRow)	'当日納品区分
					xHaisou(PCOL_HAISOUCD,xCnt)  = xWk_Haisou2(PCOL_HAISOUCD,xRow)	'配送部門CD

					'納品日
					for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
						xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						if xWk_Haisou2(xCol,xRow) = "" or isNull(xWk_Haisou2(xCol,xRow)) then 
							xTemp = xCol - 2
							if xTemp < 1 then 
								xTemp = xTemp + 7
							end if
						else
							xTemp = xWk_Haisou2(xCol,xRow)
						end if
						xTempCol = xCol - (xBWeekDay - 1) 
						if xTempCol < PCOL_NOUHIN1 then
							xTempCol = xTempCol + 7
						end if
						xHaisou(xTempCol,xCnt) = xTemp					'納品日
					next

					for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
						xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						if cint(xHBDaySpan) > 7 then
							if cint(xHaisou(xCol,xCnt)) > 0 then
								xHaisou(xCol,xCnt) = cint(xHaisou(xCol,xCnt)) + 10
							end if
						end if
					next

					'①休日の設定
					for xDaySpan = 0 to 6
						xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						'仕入先カレンダから該当データ抽出
						xSql = " SELECT 休日区分,日付,納品日,配送ﾊﾟﾀｰﾝCD,営業所CD "
						xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
						xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
						xSql = xSql & "   AND 日付 = '" & xTempDay & "'"
						xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
						xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
						xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
						xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
						if clng(xHaisou(PCOL_TOUNOUKBN,xCnt)) = 1 then
							xSql = xSql & " AND 休日区分=0"
						end if
						xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"

						select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
						case SQL_SUCCESS
							if cstr(xCalender(0,0)) ="0" then	'休日区分が0：休日は納品なし
								xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
							end if
						case SQL_NG
						'ｴﾗｰ
							call asDisplayMsg(99)
							exit function
						end select
					next

					'②納品日の一時取消(納品日の変更対応)
					for xDaySpan = 0 to 6
						xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						'仕入先カレンダから例外納品日を調べる
						xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
						xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
						xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
						xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
						xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
						xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
						xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
						xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
						xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"

						select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
						case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
							xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
							xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
							xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
							xSql = xSql & "   AND 日付 = '" & xCalender(2,0) & "'"
							xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
							xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
							xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
							xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
							xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"

							select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
							case SQL_SUCCESS
								if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
								'ｶﾚﾝﾀﾞの採用				   
									'配送追加
									if xCalender(3,0) <> xCalender(2,0) then '当日発注でない
										xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = "0"
									end if
								end if
							case SQL_NG
							'ｴﾗｰ
								call asDisplayMsg(99)
								exit function
							end select
						case SQL_NG
						'ｴﾗｰ
							call asDisplayMsg(99)
							exit function
						end select
					next

					'③休日の設定(臨時配送設定)
					for xDaySpan = 0 to 6
						xTempDay = Format(DateAdd("d",xDaySpan,agstrBaseDay),"yyyy/mm/dd")
						xHBDaySpan = DateDiff("d",agstrHattyuDay,xTempDay)
						'仕入先カレンダから例外納品日を調べる
						xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
						xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
						xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
						xSql = xSql & "   AND 納品日 = '" & xTempDay & "'"
						xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
						xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
						xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
						xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
						xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"

						select case cfMkArraySearchData(xSql,xTemp,xCalender,false)
						case SQL_SUCCESS	'データ存在 ＝ 特別配送設定アリ
							xSql = " SELECT 休日区分,納品日,日付,発注日,配送ﾊﾟﾀｰﾝCD,営業所CD "
							xSql = xSql & " ,店舗CD,企業CD FROM M_仕入先ｶﾚﾝﾀﾞ "
							xSql = xSql & " WHERE 仕入先CD = " & xWk_Haisou2(PCOL_GYOSYA,xRow)
							xSql = xSql & "   AND 日付 = '" & xCalender(2,0) & "'"
							xSql = xSql & "   AND (配送ﾊﾟﾀｰﾝCD = " & xWk_Haisou2(PCOL_HAIPTNCD,xRow) & " OR 配送ﾊﾟﾀｰﾝCD=99999)"
							xSql = xSql & "   AND (営業所CD = " & xWk_Haisou2(PCOL_EIGYO,xRow) & " OR 営業所CD = 0)"
							xSql = xSql & "   AND (店舗CD = " & aglngTenpoCd & " OR 店舗CD = 0)"
							xSql = xSql & "   AND (企業CD = " & aglngKigyoCd & " OR 企業CD = 0)"
							xSql = xSql & " ORDER BY 店舗CD DESC,営業所CD DESC,企業CD DESC,配送ﾊﾟﾀｰﾝCD,休日区分 DESC"

							select case cfMkArraySearchData(xSql,xTemp,xTempCalender,false)
							case SQL_SUCCESS
								if xCalender(1,0) = xTempCalender(1,0) AND xCalender(3,0) = xTempCalender(3,0) then
								'ｶﾚﾝﾀﾞの採用				   
									'配送追加
									if xCalender(3,0) >= agstrHattyuDay AND xCalender(3,0) <> xCalender(2,0) then 'まだ発注日が過ぎていない　&　当日発注でない
										xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = WeekDay(xCalender(3,0))
										if xHBDaySpan > 7 then
											xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) = xHaisou(PCOL_NOUHIN1+xDaySpan,xCnt) + 10
										end if
									end if
								end if
							case SQL_NG
							'ｴﾗｰ
								call asDisplayMsg(99)
								exit function
							end select
						case SQL_NG
						'ｴﾗｰ
							call asDisplayMsg(99)
							exit function
						end select
					next
							
					xDaySpan = DateDiff("d",agstrBaseDay,agstrHattyuDay)
					'日付<=発注日は入力不可("0")にする
					xTemp = PCOL_NOUHIN7-(6-xDaySpan)
					if xTemp > PCOL_NOUHIN7 then
						xTemp = PCOL_NOUHIN7
					end if
					for xCol = PCOL_NOUHIN1 to xTemp
						xHaisou(xCol,xCnt) = "0"
					next
					for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN7
						if cint(xHaisou(xCol,xCnt)) > 0 and cint(xHaisou(xCol,xCnt)) < 8 then
							xTempDay = Format(DateAdd("d",xCol-PCOL_NOUHIN1,agstrBaseDay),"yyyy/mm/dd")
							xDaySpan = cint(WeekDay(xTempDay))-cint(xHaisou(xCol,xCnt))
							if xDaySpan < 0 then
								xDaySpan = xDaySpan + 7
							end if
							xTempDay = Format(DateAdd("d",-1*xDaySpan,xTempDay),"yyyy/mm/dd")
							if agstrHattyuDay > xTempDay then
								xHaisou(xCol,xCnt) = "0"
							end if
						end if
					next
					
					if xNow = agstrHattyuDay then
						'発注締時間の取得
						if cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xWk_Haisou2(PCOL_GYOSYA,xRow),_ 
											xWk_Haisou2(PCOL_EIGYO,xRow),agstrHattyuDay,_
											xNohinKbn,xWk_Haisou2(PCOL_HAIPTNCD,xRow),xShimeTime) = false then
							exit function
						end if

						
						'締時刻(切替時間考慮)
						if cstr(xKirikaeTime) >= cstr(xShimeTime) and xShimeTime<>"" then
							xTemp = 24 + cint(left(xShimeTime,2)) 
							xShimeTime = xTemp & right(xShimeTime,3)
						end if
						'締時間を過ぎている
						if xTime >= xShimeTime then
							for xCol = PCOL_NOUHIN1 to PCOL_NOUHIN1 + 6
								if cint(xHaisou(xCol,xCnt)) = cint(xHWeekDay) then
									xHaisou(xCol,xCnt) = "0"
								end if
							next
						end if
					end if

					xCnt = xCnt + 1		'ﾊﾟﾀｰﾝ件数
				next	
			next
		end select
	end if


	afGetHaisoData = true

End function
%>

<%
function afSetCalcData() 
'************************************************************************
'*  関数名　　: afSetCalcData() 
'*  版数　　　: 001
'*  機能概要　: 食材計算値のセット(WK更新)
'*  引数　　　: 無し
'*  戻り値　　: true:成功, false:失敗
'*  備考　　　:
'*  更新履歴　: 2005/05/19 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xRow		'ｶｳﾝﾀ
Dim xIdx		'ｶｳﾝﾀ
Dim xFrom
Dim xTo
Dim xHattyuSu()
Dim xTempSu

Dim xWhere		'WHERE文
Dim xUnionWhere	'WHERE文
Dim xJoin		'発注分類JOIN
Dim xYusenNo	'優先順位
Dim	xBaseDayTo	'基点日+6日

On Error Resume Next

	afSetCalcData = false	'戻値初期化

	'DB接続
	if not(cfConnectDatabase) then
		exit function
	end if

	objConn.beginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	xBaseDayTo = Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd")

	'JOIN,WHERE文作成
	if aglngHBunruiCd <> "0" then
		'if Len(aglngHBunruiCd)>4 then
		if left(aglngHBunruiCd,1) = "G" then
		'業態ｵｰﾀﾞﾌﾞｯｸ
			xJoin = " LEFT JOIN M_店舗 " & _
				    "   ON VM_企業店舗食材.企業CD = M_店舗.企業CD " & _
				    "  AND VM_企業店舗食材.店舗CD = M_店舗.店舗CD " & _
				    " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ " & _
				    "   ON VM_企業店舗食材.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD " & _
				    "  AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD " & _
				    "  AND VM_企業店舗食材.企業食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD " & _
				    "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Right(aglngHBunruiCd,Len(aglngHBunruiCd)-1)
			'	    "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & Right(aglngHBunruiCd,4)
			xWhere = " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusenNo = "M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		else
			xJoin = " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ " & _
				    "   ON VM_企業店舗食材.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD " & _
				    "  AND VM_企業店舗食材.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD " & _
				    "  AND VM_企業店舗食材.企業食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD " & _
				    "  AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHBunruiCd
			xWhere = " AND M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusenNo = "M_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		end if
	else
		xYusenNo = "0"
	end if
	
	'WHERE文作成
	if aglngBunruiCd <> "NOSELECT" then
		xWhere = xWhere & " AND VM_企業店舗食材.大分類CD = " & aglngBunruiCd
	end if		
	xUnionWhere = xWhere

	'SQL発行：◆SQLが参照テーブル上限に達しているので更新実行を2回に分ける◆
	for xIdx = 1 To 2
		if xIdx = 1 then
			xFrom = 0
			xTo   = 3
		else
			xFrom = 4
			xTo   = 6
		end if

		xSql = " UPDATE WH_週間発注入力2 SET "
		'既に発注済数量がセットされているので、NULL更新しないようにする
		for xRow = xFrom To xTo
			xSql = xSql & "発注量" & xRow & " = "
			xSql = xSql & "CASE WHEN 納品日" & xRow & " = 0 THEN 発注量" & xRow & " ELSE ("
			xSql = xSql & "CASE WHEN 訂正数量.予数" & xRow & " IS NULL "
			xSql = xSql & "     THEN 発注量" & xRow & " "
			xSql = xSql & "     ELSE 訂正数量.予数" & xRow & " END) END ,"
		next
		xSql = left(xSql,len(xSql) - 1)		'カンマのカット

		'発注予定数の取得(発行)
		xSql = xSql & "FROM WH_週間発注入力2 "
		xSql = xSql & "INNER JOIN "
		if xIdx = 1 then
			xSql = xSql & "(SELECT 予数0,予数1,予数2,予数3,企業CD,店舗CD,仕入先CD,企業食材CD,業者食材CD "
		else
			xSql = xSql & "(SELECT 予数4,予数5,予数6,企業CD,店舗CD,仕入先CD,企業食材CD,業者食材CD "
		end if
		xSql = xSql & " FROM ("
		if xIdx = 1 then
			xSql = xSql & " SELECT CEILING(予定数0.訂正数量 / VM_企業店舗食材.発注入数) AS 予数0"
			xSql = xSql & ",CEILING(予定数1.訂正数量 / VM_企業店舗食材.発注入数) AS 予数1"
			xSql = xSql & ",CEILING(予定数2.訂正数量 / VM_企業店舗食材.発注入数) AS 予数2"
			xSql = xSql & ",CEILING(予定数3.訂正数量 / VM_企業店舗食材.発注入数) AS 予数3"
		else
			xSql = xSql & " SELECT CEILING(予定数4.訂正数量 / VM_企業店舗食材.発注入数) AS 予数4"
			xSql = xSql & ",CEILING(予定数5.訂正数量 / VM_企業店舗食材.発注入数) AS 予数5"
			xSql = xSql & ",CEILING(予定数6.訂正数量 / VM_企業店舗食材.発注入数) AS 予数6"
		end if
		xSql = xSql & ",VM_企業店舗食材.企業CD,VM_企業店舗食材.店舗CD"
		xSql = xSql & ",VM_企業店舗食材.仕入先CD,VM_企業店舗食材.企業食材CD"
		xSql = xSql & ",VM_企業店舗食材.業者食材CD"
		xSql = xSql & " FROM (SELECT * FROM VM_企業店舗食材 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd &") VM_企業店舗食材"
		xSql = xSql & " LEFT JOIN M_店舗仕入先選択 M_店舗仕入先選択"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_店舗仕入先選択.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_店舗仕入先選択.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.仕入先CD = M_店舗仕入先選択.仕入先CD" 
		
		xSql = xSql & " " & xJoin
		
		for xRow = xFrom To xTo
			xSql = xSql & " LEFT JOIN (SELECT H_ﾒﾆｭｰ予測訂正F.企業CD,H_ﾒﾆｭｰ予測訂正F.店舗CD,"
			xSql = xSql & "            H_ﾒﾆｭｰ予測訂正F.企業食材CD,H_ﾒﾆｭｰ予測訂正F.部門CD,H_ﾒﾆｭｰ予測訂正F.納品日,"
			xSql = xSql & "            H_ﾒﾆｭｰ予測訂正F.訂正数量,"
			xSql = xSql & "            H_ﾒﾆｭｰ予測訂正F.科目CD 指定科目CD,M_大分類.科目CD 分類科目CD "
			xSql = xSql & "            FROM H_ﾒﾆｭｰ予測訂正F "
			xSql = xSql & "            LEFT JOIN VM_企業店舗食材 "
			xSql = xSql & "            ON H_ﾒﾆｭｰ予測訂正F.企業CD = VM_企業店舗食材.企業CD"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測訂正F.店舗CD = VM_企業店舗食材.店舗CD"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測訂正F.企業食材CD = VM_企業店舗食材.企業食材CD"
			xSql = xSql & "              LEFT JOIN M_大分類 "
			xSql = xSql & "              ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
			xSql = xSql & "              AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "            WHERE H_ﾒﾆｭｰ予測訂正F.企業CD = " & aglngKigyoCd
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測訂正F.店舗CD = " & aglngTenpoCd 
			xSql = xSql & "   ) AS 予定数" & xRow
			xSql = xSql & "    ON VM_企業店舗食材.企業CD = 予定数" & xRow & ".企業CD"
			xSql = xSql & "   AND VM_企業店舗食材.店舗CD = 予定数" & xRow & ".店舗CD"
			xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = 予定数" & xRow & ".企業食材CD"
			xSql = xSql & "   AND 予定数" & xRow & ".納品日 = '" & Format(DateAdd("d",xRow,agstrBaseDay),"yyyy/mm/dd") & "'" 
			xSql = xSql & "   AND 予定数" & xRow & ".部門CD = " & aglngBumonCd
			'科目追加
			xSql = xSql & "   AND (予定数" & xRow & ".指定科目CD = " & aglngKamokuCd
			xSql = xSql & "   OR  (予定数" & xRow & ".指定科目CD = 0"
			xSql = xSql & "       AND 予定数" & xRow & ".分類科目CD = " & aglngKamokuCd & ")) "
		next
		xSql = xSql & " WHERE VM_企業店舗食材.企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = " & aglngTenpoCd 
		if cint(agintTenpoKbn) = 2 then
			xSql = xSql & "   AND (VM_企業店舗食材.配送区分 = 0 AND VM_企業店舗食材.配送部門CD = 0)" 
		end if
		xSql = xSql & "   AND 新仕入先開始日 > '" & agstrBaseDay & "'"
		xSql = xSql & "   AND 取扱開始日 <= '" & xBaseDayTo & "'"
		xSql = xSql & "   AND 取扱終了日 > '" & agstrBaseDay & "'" & xWhere
		if ccur(aglngGyosyaCd) <> 0 then
			xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
			xSql = xSql & "            THEN ("		'配送部門の場合は通常の仕入先への発注となる
			xSql = xSql & "              CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.仕入先CD " 
			xSql = xSql & "                   ELSE VM_企業店舗食材.配送部門CD END) " 
			xSql = xSql & "            ELSE VM_企業店舗食材.仕入先CD END = " & aglngGyosyaCd
		end if

		xSql = xSql & " UNION"
		if xIdx = 1 then
			xSql = xSql & " SELECT CEILING(予定数0.訂正数量 / VM_企業店舗食材.発注入数) AS 予数0"
			xSql = xSql & ",CEILING(予定数1.訂正数量 / VM_企業店舗食材.発注入数) AS 予数1"
			xSql = xSql & ",CEILING(予定数2.訂正数量 / VM_企業店舗食材.発注入数) AS 予数2"
			xSql = xSql & ",CEILING(予定数3.訂正数量 / VM_企業店舗食材.発注入数) AS 予数3"
		else
			xSql = xSql & " SELECT CEILING(予定数4.訂正数量 / VM_企業店舗食材.発注入数) AS 予数4"
			xSql = xSql & ",CEILING(予定数5.訂正数量 / VM_企業店舗食材.発注入数) AS 予数5"
			xSql = xSql & ",CEILING(予定数6.訂正数量 / VM_企業店舗食材.発注入数) AS 予数6"
		end if
		xSql = xSql & ",VM_企業店舗食材.企業CD,VM_企業店舗食材.店舗CD"
		xSql = xSql & ",VM_企業店舗食材.新仕入先CD,VM_企業店舗食材.企業食材CD"
		xSql = xSql & ",VM_企業店舗食材.新業者食材CD"
		xSql = xSql & " FROM (SELECT * FROM VM_企業店舗食材 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd &") VM_企業店舗食材"
		xSql = xSql & " LEFT JOIN M_店舗仕入先選択 M_新店舗仕入先選択"
		xSql = xSql & "    ON VM_企業店舗食材.企業CD = M_新店舗仕入先選択.企業CD"
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = M_新店舗仕入先選択.店舗CD"
		xSql = xSql & "   AND VM_企業店舗食材.新仕入先CD = M_新店舗仕入先選択.仕入先CD"
		
		xSql = xSql & " " & xJoin
				
		for xRow = xFrom To xTo
			xSql = xSql & " LEFT JOIN (SELECT H_ﾒﾆｭｰ予測訂正F.企業CD,H_ﾒﾆｭｰ予測訂正F.店舗CD,"
			xSql = xSql & "            H_ﾒﾆｭｰ予測訂正F.企業食材CD,H_ﾒﾆｭｰ予測訂正F.部門CD,H_ﾒﾆｭｰ予測訂正F.納品日,"
			xSql = xSql & "            H_ﾒﾆｭｰ予測訂正F.訂正数量,"
			xSql = xSql & "            H_ﾒﾆｭｰ予測訂正F.科目CD 指定科目CD,M_大分類.科目CD 分類科目CD "
			xSql = xSql & "            FROM H_ﾒﾆｭｰ予測訂正F "
			xSql = xSql & "            LEFT JOIN VM_企業店舗食材 "
			xSql = xSql & "            ON H_ﾒﾆｭｰ予測訂正F.企業CD = VM_企業店舗食材.企業CD"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測訂正F.店舗CD = VM_企業店舗食材.店舗CD"
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測訂正F.企業食材CD = VM_企業店舗食材.企業食材CD"
			xSql = xSql & "              LEFT JOIN M_大分類 "
			xSql = xSql & "              ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
			xSql = xSql & "              AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
			xSql = xSql & "            WHERE H_ﾒﾆｭｰ予測訂正F.企業CD = " & aglngKigyoCd
			xSql = xSql & "            AND H_ﾒﾆｭｰ予測訂正F.店舗CD = " & aglngTenpoCd 
			xSql = xSql & "   ) AS 予定数" & xRow
			xSql = xSql & "    ON VM_企業店舗食材.企業CD = 予定数" & xRow & ".企業CD"
			xSql = xSql & "   AND VM_企業店舗食材.店舗CD = 予定数" & xRow & ".店舗CD"
			xSql = xSql & "   AND VM_企業店舗食材.企業食材CD = 予定数" & xRow & ".企業食材CD"
			xSql = xSql & "   AND 予定数" & xRow & ".納品日 = '" & Format(DateAdd("d",xRow,agstrBaseDay),"yyyy/mm/dd") & "'" 
			xSql = xSql & "   AND 予定数" & xRow & ".部門CD = " & aglngBumonCd
			'科目追加
			xSql = xSql & "   AND (予定数" & xRow & ".指定科目CD = " & aglngKamokuCd
			xSql = xSql & "   OR  (予定数" & xRow & ".指定科目CD = 0"
			xSql = xSql & "       AND 予定数" & xRow & ".分類科目CD = " & aglngKamokuCd & ")) "
		next
		xSql = xSql & " WHERE VM_企業店舗食材.企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD = " & aglngTenpoCd 
		if cint(agintTenpoKbn) = 2 then
			xSql = xSql & "   AND (VM_企業店舗食材.配送区分 = 0 AND VM_企業店舗食材.配送部門CD = 0)" 
		end if
		xSql = xSql & "   AND 新仕入先開始日 <= '" & xBaseDayTo & "'"
		xSql = xSql & "   AND 新取扱開始日 <= '" & xBaseDayTo & "'"
		xSql = xSql & "   AND 新取扱終了日 > 新仕入先開始日" & xUnionWhere
		if ccur(aglngGyosyaCd) <> 0 then
			xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.配送区分 = 1 OR VM_企業店舗食材.配送部門CD <> 0 " 
			xSql = xSql & "            THEN ("		'配送部門の場合は通常の仕入先への発注となる
			xSql = xSql & "              CASE WHEN " & agintTenpoKbn & " = 2 THEN VM_企業店舗食材.新仕入先CD " 
			xSql = xSql & "                   ELSE VM_企業店舗食材.配送部門CD END) " 
			xSql = xSql & "            ELSE VM_企業店舗食材.新仕入先CD END = " & aglngGyosyaCd
		end if
		xSql = xSql & " ) AS UN訂正数量 "
		xSql = xSql & " ) AS 訂正数量 "
		xSql = xSql & "ON WH_週間発注入力2.企業CD = 訂正数量.企業CD "
		xSql = xSql & "AND WH_週間発注入力2.店舗CD = 訂正数量.店舗CD "
		xSql = xSql & "AND WH_週間発注入力2.食材CD = 訂正数量.企業食材CD "
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"

		'SQL実行	   
		objConn.execute xSql
		'ｴﾗｰﾁｪｯｸ
		if err<>0 then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call asDisplayMsg(SQL_NG)
			exit function
		end if
	next

	'金額の再計算
	xSql = " UPDATE WH_週間発注入力2 SET "
	xSql = xSql & "金額 = ROUND(("
	xSql = xSql & "ISNULL(発注量0,0) + "
	xSql = xSql & "ISNULL(発注量1,0) + "
	xSql = xSql & "ISNULL(発注量2,0) + "
	xSql = xSql & "ISNULL(発注量3,0) + "
	xSql = xSql & "ISNULL(発注量4,0) + "
	xSql = xSql & "ISNULL(発注量5,0) + "
	xSql = xSql & "ISNULL(発注量6,0) "
	xSql = xSql & ") * 単価 * 入数,2,0) "
	xSql = xSql & "WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "  AND 作成日時 = '" & agstrWkTime & "'"

	'SQL実行	   
	objConn.execute xSql
	'ｴﾗｰﾁｪｯｸ
	if err<>0 then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		call asDisplayMsg(SQL_NG)
		exit function
	end if
	
	objConn.CommitTrans		'ｺﾐｯﾄ
	
	'DB接続解除
	call cfCloseDatabase
	
	afSetCalcData = true	'戻値設定
	
end function
%>

<%
function afUpdateWK() 
'************************************************************************
'*  関数名　　: afUpdateWK() 
'*  版数　　　: 001
'*  機能概要　: WK更新
'*  引数　　　: 無し
'*  戻り値　　: true:成功, false:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*  　　　　　: 2005/06/20 Ver 002 金額計算時に発注入数を加味するように修正  by toho大森
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xRow		'ｶｳﾝﾀ
Dim xIdx		'ｶｳﾝﾀ
Dim xHattyuSu()
Dim xTempSu

On Error Resume Next

	afUpdateWK = false	'戻値初期化
	
	'表示件数取得
	xTempSu = Split(Request("hidSyokuzaiCD"),",")
	'配列定義
	redim preserve xHattyuSu(11,ubound(xTempSu))

	'食材CDｾｯﾄ
	for xRow = 0 to ubound(xHattyuSu,2)
		xHattyuSu(7,xRow)=Trim(xTempSu(xRow))
	next
	'仕入先CDｾｯﾄ
	xTempSu = Split(Request("hidShiireCd"),",")
	for xRow = 0 to ubound(xHattyuSu,2)
		xHattyuSu(9,xRow)=ccur(Trim(xTempSu(xRow)))
	next
	'仕入先食材CDｾｯﾄ
	xTempSu = Split(Request("hidGSyokuzaiCD"),",")
	for xRow = 0 to ubound(xHattyuSu,2)
		xHattyuSu(10,xRow)=cstr(Trim(xTempSu(xRow)))
	next
	'単価ｾｯﾄ
	xTempSu = Split(Request("hidTanka"),",")
	for xRow = 0 to ubound(xHattyuSu,2)
		xHattyuSu(8,xRow)=Trim(xTempSu(xRow))
	next
	'入数ｾｯﾄ
	xTempSu = Split(Request("hidIrisu"),",")
	for xRow = 0 to ubound(xHattyuSu,2)
		xHattyuSu(11,xRow)=Trim(xTempSu(xRow))
	next
	'数量ｾｯﾄ
	for xIdx = 0 to 6
		if ubound(xHattyuSu,2)=0 then
			if Trim(Request("txtSu" & xIdx)) = "" then
				xHattyuSu(xIdx,0)=0
			else
				xHattyuSu(xIdx,0)=ccur(Request("txtSu" & xIdx))
			end if
		else		
			xTempSu = Split(Request("txtSu" & xIdx),",")
			for xRow = 0 to ubound(xHattyuSu,2)
				if Trim(xTempSu(xRow)) = "" then
					xHattyuSu(xIdx,xRow)=0
				else
					xHattyuSu(xIdx,xRow)=ccur(xTempSu(xRow))
				end if
			next
		end if
	next
	
	'DB接続
	if not(cfConnectDatabase) then
		exit function
	end if

	objConn.beginTrans		'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	for xRow=0 to ubound(xHattyuSu,2)
		'SQL発行
		xSql = " UPDATE WH_週間発注入力2 SET "
		xSql = xSql & " 発注量0 = " & xHattyuSu(0,xRow)
		xSql = xSql & ",発注量1 = " & xHattyuSu(1,xRow)
		xSql = xSql & ",発注量2 = " & xHattyuSu(2,xRow)
		xSql = xSql & ",発注量3 = " & xHattyuSu(3,xRow)
		xSql = xSql & ",発注量4 = " & xHattyuSu(4,xRow)
		xSql = xSql & ",発注量5 = " & xHattyuSu(5,xRow)
		xSql = xSql & ",発注量6 = " & xHattyuSu(6,xRow)
		xSql = xSql & ",金額 = ROUND(" & ((xHattyuSu(0,xRow) + xHattyuSu(1,xRow) + _
						xHattyuSu(2,xRow) + xHattyuSu(3,xRow) + xHattyuSu(4,xRow) + _
						xHattyuSu(5,xRow) + xHattyuSu(6,xRow)) * xHattyuSu(8,xRow) * xHattyuSu(11,xRow)) & ",2,0)"
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"
		xSql = xSql & "   AND 食材CD  = '" & xHattyuSu(7,xRow) & "'"
		xSql = xSql & "   AND 仕入先CD  = " & xHattyuSu(9,xRow)
		xSql = xSql & "   AND 業者食材CD  = '" & xHattyuSu(10,xRow) & "'"
		'科目追加
		xSql = xSql & "   AND 科目CD  = " & aglngKamokuCd

		'SQL実行	   
		objConn.execute xSql
		'ｴﾗｰﾁｪｯｸ
		if err<>0 then
			objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
			call asDisplayMsg(SQL_NG)
			exit function
		end if
	next
	
	objConn.CommitTrans		'ｺﾐｯﾄ
	
	'DB接続解除
	call cfCloseDatabase
	
	afUpdateWK = true	'戻値設定
	
end function
%>

<%
Function afUpdateYoteiF() 
'************************************************************************
'*  関数名　　: afUpdateYoteiF() 
'*  版数　　　: 001
'*  機能概要　: WK→H_発注予定F
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: ◆未使用◆
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'************************************************************************
	Dim xSql			'SQL
	Dim xResult			'検索結果
	Dim xRow			'ｶｳﾝﾀ
	Dim xIdx			'ｶｳﾝﾀ
	Dim xCnt			'ｶｳﾝﾀ
	Dim xHattyuSu()		'検索結果格納用
	Dim xUpdShiire()	'更新仕入先
	Dim xTempSu			'Request用
	Dim xTemp			'Temp
	Dim xUpdTime		'更新日付
	Dim xWkTime			'WK作成日時(発注日切り替え時間考慮済み)
	Dim xNowTime		'更新日付(発注日切り替え時間考慮済み)
	Dim xShimeTime		'締時間(発注日切り替え時間考慮済み)
	Dim xKirikaeTime	'発注日切替時間
	Dim xStaCnt			'ステータス表示カウント

	Const PCON_KIGYO = 0
	Const PCON_TENPO = 1
	Const PCON_BUMON = 2
	Const PCON_BASEDAY = 3
	Const PCON_SYOKUZAI = 4
	Const PCON_SU = 5
	Const PCON_KINGAKU = 12
	Const PCON_GYOSYA = 13
	Const PCON_NOHIN = 14
	'科目追加
	Const PCON_KAMOKU = 21

On Error Resume Next

	afUpdateYoteiF = false	'戻値初期化
	xUpdTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")	

			
	'DB接続
	If not(cfConnectDatabase) Then
		Call asDisplayMsg(99)
		Exit Function
	End If
		   
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData(xStr, xKirikaeTime, False)
		Case SQL_DATA_NONE,SQL_NG
			Call asDisplayMsg(99)
			Exit Function
	End Select
	'WK日設定
	If CStr(xKirikaeTime) >= CStr(mid(agstrWkTime,12,5)) Then
		'WK日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + Int(left(mid(agstrWkTime,12,5),2)),2) 
		xTemp = xTemp & right(mid(agstrWkTime,12,5),3)
		xWkTime = left(dateadd("d",-1,agstrWkTime),10) & " " & xTemp
	Else
		'WK日付
		xWkTime = left(agstrWkTime,16)
	End If
	'更新日設定
	If CStr(xKirikaeTime) >= CStr(mid(xUpdTime,12,5)) Then
		'更新日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + Int(left(mid(xUpdTime,12,5),2)),2)
		xTemp = xTemp & right(mid(xUpdTime,12,5),3)
		xNowTime = left(dateadd("d",-1,xUpdTime),10) & " " & xTemp
	Else
		'更新日付
		xNowTime = left(xUpdTime,16)
	End If
	
	'日付またぎﾁｪｯｸ
	If Left(xWkTime,10) <> Left(xNowTime,10) Then
		Call asDisplayMsg(12)
		Exit Function
	End if
	
	if agstrHattyuDay = Format(xNowTime,"yyyy/mm/dd") then
		'締時間ﾁｪｯｸ
		xSql = " SELECT WH_週間発注入力2.仕入先CD"
		xSql = xSql & ",CASE WHEN M_仕入先営業所設定.営業所CD IS NULL THEN 0 ELSE M_仕入先営業所設定.営業所CD END"
		xSql = xSql & ",M_企業仕入先.仕入先略称"
		xSql = xSql & " FROM WH_週間発注入力2 "
		xSql = xSql & " LEFT JOIN M_企業仕入先"
		xSql = xSql & "   ON WH_週間発注入力2.企業CD = M_企業仕入先.企業CD "
		xSql = xSql & "  AND WH_週間発注入力2.仕入先CD = M_企業仕入先.仕入先CD "
		xSql = xSql & " LEFT JOIN M_仕入先営業所設定"
		xSql = xSql & "   ON WH_週間発注入力2.企業CD = M_仕入先営業所設定.企業CD "
		xSql = xSql & "  AND WH_週間発注入力2.店舗CD = M_仕入先営業所設定.店舗CD "
		xSql = xSql & "  AND WH_週間発注入力2.仕入先CD = M_仕入先営業所設定.仕入先CD "
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"
		xSql = xSql & " GROUP BY WH_週間発注入力2.仕入先CD,M_企業仕入先.仕入先略称"
		xSql = xSql & "         ,CASE WHEN M_仕入先営業所設定.営業所CD IS NULL THEN 0 ELSE M_仕入先営業所設定.営業所CD END"

		select case cfMkArraySearchData(xSql,xRow,xUpdShiire,false)
			case SQL_NG,SQL_DATA_NONE
				call asDisplayMsg(99)
				exit function
		end select
		
		for xRow = 0 to Ubound(xUpdShiire,2)
			xShimeTime = afGetShimeTime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(0,xRow),xUpdShiire(1,xRow),agstrHattyuDay) 

			'更新日設定
			if cstr(xKirikaeTime) >= cstr(xShimeTime) then
			'更新日付－1 & 時刻に24を加える
				xTemp = cfZeroFmt(24 + int(left(xShimeTime,2)),2) 
				xTemp = xTemp & right(xShimeTime,3)
				xShimeTime = agstrHattyuDay & " " & xTemp
			else
			'更新日付
				xShimeTime = agstrHattyuDay & " " & xShimeTime
			end if
			'締時間またぎﾁｪｯｸ
			if xShimeTime <= xNowTime and xShimeTime >= xWkTime then
				xCnt = cfArrayCount(agstrShimeOut,2) 
				err = 0
				redim preserve agstrShimeOut(1,xCnt)
				agstrShimeOut(0,xCnt) = xUpdShiire(0,xRow)
				agstrShimeOut(1,xCnt) = xUpdShiire(2,xRow)
				xSql = " DELETE FROM WH_週間発注入力2 "
				xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
				xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"
				xSql = xSql & "   AND 仕入先CD  = " & xUpdShiire(0,xRow)

				objConn.execute xSql
				'ｴﾗｰﾁｪｯｸ
				if err<>0 then
					call asDisplayMsg(99)
					exit function
				end if				
			end if
		next
	end if
	
	xSql = " SELECT 企業CD,店舗CD,部門CD,基点日,食材CD"
	xSql = xSql & ",発注量0,発注量1,発注量2,発注量3,発注量4,発注量5,発注量6"
	xSql = xSql & ",単価,仕入先CD"
	xSql = xSql & ",納品日0,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6"
	'科目追加
	xSql = xSql & ",科目CD"
	xSql = xSql & " FROM WH_週間発注入力2 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrWkTime & "'"
	xSql = xSql & " ORDER BY 仕入先CD "	

	select case cfMkArraySearchData(xSql,xRow,xHattyuSu,false)
	case SQL_NG,SQL_DATA_NONE
	'ｴﾗｰ
		xCnt = cfArrayCount(agstrShimeOut,2) 
		if xCnt > 0 then
			call asDisplayMsg(11)
		else
			call asDisplayMsg(99)
		end if
		exit function
	end select
	
	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	xStaCnt=0	
	for xRow = 0 to ubound(xHattyuSu,2)
'☆☆☆　Satus表示　☆☆☆☆
		if (cint(ubound(xHattyuSu,2))+1)/20*xStaCnt<xRow then
			call csSetPGSTATUS_Bar(1)
			xStaCnt=xStaCnt+1
		end if
'☆☆☆　Satus表示　☆☆☆☆
		for xIdx = 0 to 6 
			if cint(xHattyuSu(PCON_NOHIN+xIdx,xRow)) > 0 then	
			'TEXT部だけ更新
				'SQL発行
				xSql = " SELECT 更新日付 FROM H_発注予定F "
				xSql = xSql & " WHERE 企業CD = " & xHattyuSu(PCON_KIGYO,xRow)
				xSql = xSql & "   AND 店舗CD = " & xHattyuSu(PCON_TENPO,xRow)
				xSql = xSql & "   AND 部門CD = " & xHattyuSu(PCON_BUMON,xRow)
				'科目追加
				xSql = xSql & "   AND 科目CD = " & xHattyuSu(PCON_KAMOKU,xRow)
				xSql = xSql & "   AND 納品日  = '" & Format(DateAdd("d",xIdx,xHattyuSu(PCON_BASEDAY,xRow)),"yyyy/mm/dd") & "'"
				xSql = xSql & "   AND 企業食材CD  = '" & xHattyuSu(PCON_SYOKUZAI,xRow) & "'" 

				select case cfGetSearchData(xSql,xTemp,false)
				case SQL_SUCCESS
					'他ﾕｰｻﾞからの更新ﾁｪｯｸ
					if xTemp >= agstrWkTime then
						objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
						call asDisplayMsg(10)
						exit function
					end if
					'SQL発行
					xSql = " UPDATE H_発注予定F SET"
					xSql = xSql & " 仕入先CD = " & xHattyuSu(PCON_GYOSYA,xRow)
					xSql = xSql & ",発注予定数量 = " & xHattyuSu(PCON_SU+xIdx,xRow)
					xSql = xSql & ",発注予定金額 = ROUND(" & xHattyuSu(PCON_KINGAKU,xRow)*xHattyuSu(PCON_SU+xIdx,xRow) & ",2,0)"
					xSql = xSql & ",ﾕｰｻﾞID = '" & agstrUserID & "'"
					xSql = xSql & ",更新日付 = '" & xUpdTime & "'"
					xSql = xSql & " WHERE 企業CD = " & xHattyuSu(PCON_KIGYO,xRow)
					xSql = xSql & "   AND 店舗CD = " & xHattyuSu(PCON_TENPO,xRow)
					xSql = xSql & "   AND 部門CD = " & xHattyuSu(PCON_BUMON,xRow)
					'科目追加
					xSql = xSql & "   AND 科目CD = " & xHattyuSu(PCON_KAMOKU,xRow)
					xSql = xSql & "   AND 納品日  = '" & Format(DateAdd("d",xIdx,xHattyuSu(PCON_BASEDAY,xRow)),"yyyy/mm/dd") & "'"
					xSql = xSql & "   AND 企業食材CD  = '" & xHattyuSu(PCON_SYOKUZAI,xRow) & "'" 				

					'SQL実行	   
					objConn.execute xsql
					'ｴﾗｰﾁｪｯｸ
					if err<>0 then
						objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
						call asDisplayMsg(99)
						exit function
					end if
				case SQL_DATA_NONE
					'数量ﾁｪｯｸ
					if ccur(xHattyuSu(PCON_SU+xIdx,xRow))<>0 then
						'SQL発行
						xSql = " INSERT INTO H_発注予定F ("
						xSql = xSql & " 企業CD,店舗CD,部門CD,仕入先CD"
						xSql = xSql & ",企業食材CD,発注予定数量,発注予定金額,納品日,発注日"
						xSql = xSql & ",ﾕｰｻﾞID,更新日付"
						'科目追加
						xSql = xSql & ",科目CD) "
						xSql = xSql & " VALUES ("
						xSql = xSql & xHattyuSu(PCON_KIGYO,xRow) & "," & xHattyuSu(PCON_TENPO,xRow) & ","
						xSql = xSql & xHattyuSu(PCON_BUMON,xRow) & "," & xHattyuSu(PCON_GYOSYA,xRow) & ",'"
						xSql = xSql & xHattyuSu(PCON_SYOKUZAI,xRow) & "',"
						xSql = xSql & xHattyuSu(PCON_SU+xIdx,xRow) & ",ROUND(" & xHattyuSu(PCON_KINGAKU,xRow)*xHattyuSu(PCON_SU+xIdx,xRow) & ",2,0),'"
						xSql = xSql & Format(DateAdd("d",xIdx,xHattyuSu(PCON_BASEDAY,xRow)),"yyyy/mm/dd") & "','','"
						xSql = xSql & agstrUserID & "','" & xUpdTime & "',"
						'科目追加
						xSql = xSql & xHattyuSu(PCON_KAMOKU,xRow) & ")"

						'SQL実行	   
						objConn.execute xSql
						'ｴﾗｰﾁｪｯｸ
						if err<>0 then
							objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
							call asDisplayMsg(99)
							exit function
						end if
					end if		   		
				case SQL_NG
				'ｴﾗｰ
					objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
					call asDisplayMsg(99)
					exit function
				end select
			end if
		next
	next
	
	objConn.CommitTrans	'ｺﾐｯﾄ
	'DB接続解除
	call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	for xRow=xStaCnt to 19
		call csSetPGSTATUS_Bar(1)
	next
'☆☆☆　Satus表示　☆☆☆☆

	xCnt = cfArrayCount(agstrShimeOut,2) 
	if xCnt > 0 then
		call asDisplayMsg(11)
	else
		afUpdateYoteiF = true	'戻値設定
	end if
	
	
end function
%>

<%
function afGetShimeTime(pKigyoCD,pTenpoCD,pShiireCD,pEigyoCD,pHaccyuday)
'************************************************************************
'*  関数名　　: afGetShimeTime
'*  版数　　　: 001
'*  機能概要　: 発注締時間取得
'*  引数　　　: pKigyoCD:企業CD, pTenpoCD:店舗CD
'*  引数　　　: pShiireCD:仕入先CD, pEigyoCD:営業所CD, pHaccyuday:発注日
'*  戻り値　　: 締時間 ,NO:ﾃﾞｰﾀ無し,空ﾃﾞｰﾀ時はｴﾗｰ
'*  備考　　　: ◆未使用◆
'*  更新履歴　: 2002/09/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp
Dim xSql
	
	
	'当日発注締時間の取得
	xSql = " SELECT 発注締時間 FROM M_発注締時間" & _
	       " WHERE (企業CD = " & pKigyoCD & " OR 企業CD = 0)" & _
		   "   AND 仕入先CD = " & pShiireCD & " " & _
		   "   AND (発注曜日 = " & WeekDay(pHaccyuday) & " OR 発注日 = '" & pHaccyuday & "')" & _
		   "   AND (営業所CD = " & pEigyoCD & " OR 営業所CD = 0)" & _
		   "   AND (店舗CD = " & pTenpoCD & " OR 店舗CD = 0)" & _
		   "   AND 当日納品区分 = 0" & _
		   " ORDER BY 発注曜日,店舗CD DESC,営業所CD DESC,企業CD DESC"
	Select case cfGetSearchData(xSql,xTemp,false)
	case SQL_DATA_NONE
		xTemp = "NO"
	case SQL_NG
	'ｴﾗｰ
		xTemp = ""
	end select
	
	afGetShimeTime = xTemp

end function
%>

<%
function afUpdateHacchuF() 
'************************************************************************
'*  関数名      : afUpdateHacchuF() 
'*  機能概要    : WK→H_発注F
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2005/03/21 Ver 001 版数を001とする  by toho大森
'*              : 2005/06/28 Ver 002 金額計算時に発注入数を加味するように修正⇒バグ対応  by toho大森
'*              : Rev 12.6.26 発注ログ出力 by 鈴木
'************************************************************************
	Dim xSql			'SQL
	Dim xRow			'ｶｳﾝﾀ
	Dim xIdx			'ｶｳﾝﾀ
	Dim xHattyuSu()		'検索結果格納用
	Dim xUpdShiire()	'更新仕入先
	Dim xTemp			'Temp
	Dim xUpdTime		'更新日付
	Dim xWkTime			'WK作成日時(発注日切り替え時間考慮済み)
	Dim xNowTime		'更新日付(発注日切り替え時間考慮済み)
	Dim xKirikaeTime	'発注日切替時間
	Dim xStaCnt			'ステータス表示カウント
	Dim xUpdIdx			'INDEX
	Dim xWkData()		'更新対照ﾃﾞｰﾀ
	Dim xChkTime		'更新ﾁｪｯｸ時間	
	Dim xUpdDate		'更新日付
	Dim xShimeFlg		'締またぎﾌﾗｸﾞ
	Dim xToDay			'本日度
	Dim xUpdCount
	Dim xCommitFlag
	
	Const PCON_KIGYO    = 0
	Const PCON_TENPO    = 1
	Const PCON_BUMON    = 2
	Const PCON_BASEDAY  = 3
	Const PCON_SYOKUZAI = 4
	Const PCON_SU       = 5
	Const PCON_KINGAKU  = 12
	Const PCON_GYOSYA   = 13
	Const PCON_NOHIN    = 14
	Const PCON_KAMOKU   = 21

On Error Resume Next
	
	afUpdateHacchuF = False
	
	'現在日時取得
	xUpdTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")	
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(99)
		Exit Function
	End If
	
	'M_ｺﾝﾄﾛｰﾙからデータ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	Select Case cfGetSearchData(xStr, xKirikaeTime, False)
		Case SQL_DATA_NONE,SQL_NG
			Call asDisplayMsg(99)
			Exit Function
	End Select
	
	'WK日設定
	If CStr(xKirikaeTime) >= CStr(mid(agstrWkTime,12,5)) Then
		'WK日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + Int(left(mid(agstrWkTime,12,5),2)),2) 
		xTemp = xTemp & right(mid(agstrWkTime,12,5),3)
		xWkTime = left(dateadd("d",-1,agstrWkTime),10) & " " & xTemp
	Else
		'WK日付
		xWkTime = left(agstrWkTime,16)
	End If
	
	'更新日設定
	If CStr(xKirikaeTime) >= CStr(mid(xUpdTime,12,5)) Then
		'更新日付－1 & 時刻に24を加える
		xTemp = cfZeroFmt(24 + Int(left(mid(xUpdTime,12,5),2)),2)
		xTemp = xTemp & right(mid(xUpdTime,12,5),3)
		xNowTime = left(dateadd("d",-1,xUpdTime),10) & " " & xTemp
	Else
		'更新日付
		xNowTime = left(xUpdTime,16)
	End If
	
	'日付またぎﾁｪｯｸ
	If Left(xWkTime,10) <> Left(xNowTime,10) Then
		Call asDisplayMsg(12)
		Exit Function
	End If
	
	'更新対象仕入先検索
	xSql = ""
	xSql = xSql & "SELECT 基点日"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 配送部門CD"
	xSql = xSql & "     , 仕入先名"
	xSql = xSql & "     , 営業所CD"
	xSql = xSql & "     , 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & "  FROM WH_週間発注入力2"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "' "
	xSql = xSql & "   AND 部門CD = " & aglngBumonCd 
	xSql = xSql & " GROUP BY 基点日, 仕入先CD, 配送部門CD, 仕入先名, 営業所CD, 配送ﾊﾟﾀｰﾝCD"
	xSql = xSql & " ORDER BY 仕入先CD, 配送部門CD, 基点日"
	Select case cfMkArraySearchData(xSql, xTemp, xUpdShiire, False)	
		Case SQL_DATA_NONE
			Call asDisplayMsg(5)
			Exit Function
		Case SQL_NG
			Call asDisplayMsg(99)
			Exit Function
	End Select
	
	'仕入先(営業所,配送部門,納品日)単位での更新
	For xRow = 0 To UBound(xUpdShiire,2)
		'他ﾕｰｻﾞからの更新ﾁｪｯｸ
		xSql = ""
		xSql = xSql & "SELECT 更新日付"
		xSql = xSql & "  FROM H_発注F"
		xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
		xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
		xSql = xSql & "   AND 部門CD = " & aglngBumonCd & " "
		xSql = xSql & "   AND 更新日付 > '" & agstrWkTime & "' "
		xSql = xSql & "   AND 納品日 IN("
		For xIdx = 0 To 6 
			xSql = xSql & "'" & Format(DateAdd("d",xIdx,xUpdShiire(0,xRow)),"yyyy/mm/dd") & "',"
		Next
		xSql = left(xSql,len(xSql) - 1)		'カンマカット
		xSql = xSql & ") "
		xSql = xSql & "   AND 仕入先CD = " & xUpdShiire(1,xRow)
		xSql = xSql & "   AND 発注締ﾌﾗｸﾞ = 0 "
		xSql = xSql & "   AND 本部配送部門CD = " & xUpdShiire(2,xRow) 
		Select Case cfGetSearchData(xSql, xTemp, False)
			Case SQL_NG
				Call asDisplayMsg(99)
				Exit Function
			Case SQL_SUCCESS
				'他ユーザからの更新有り,更新は不可
				Call asDisplayMsg(10)
				Exit Function
		End Select
	Next
	
	If CStr(xKirikaeTime) >= CStr(mid(agstrWkTime,12,5)) Then
		xToDay = left(dateadd("d",-1,agstrWkTime),10)
	Else
		xToDay = left(agstrWkTime,10)
	End If
	
	'操作ログ出力(更新開始)
	Call asPutUserActionLog_Update_Start()
	
	'変数初期化
	agErrCnt  = 0
	xUpdCount = 0
	
	'▼▼▼▼▼▼▼▼▼▼ 仕入先(営業所、配送部門)別ループ ▼▼▼▼▼▼▼▼▼▼
	For xRow = 0 To UBound(xUpdShiire, 2)
		xUpdDate = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")
		xShimeFlg = False
		
		If xUpdShiire(2, xRow) = "0" Then
			'◆仕入先◆
			
			'発注締時間(通常)の取得
			xTemp=""
			If Not(cfGetShiireShime(aglngKigyoCd, aglngTenpoCd, xUpdShiire(1,xRow), xUpdShiire(2,xRow), xToDay, 0, xUpdShiire(5,xRow), xTemp)) Then
				Exit Function
			End If
			
			'締時間またぎﾁｪｯｸ
			If xTemp <> "" Then
				If CStr(xTemp) < CStr(mid(agstrWkTime,12,5)) Then
					xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
				Else
					xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
				End If
				If xChkTime > agstrWkTime And xChkTime <= xUpdDate Then
					Redim Preserve agstrShimeOut(2,agErrCnt)
					agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrShimeOut(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = True
				End If
			End If
			
			If xShimeFlg = False Then
				xTemp=""
				'当日ﾁｪｯｸ
				If Not(cfGetShiireShime(aglngKigyoCd,aglngTenpoCd,xUpdShiire(1,xRow),xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) Then
					Exit Function
				End If
				
				'締時間またぎﾁｪｯｸ
				If xTemp<>"" Then
					If CStr(xTemp) < CStr(mid(agstrWkTime,12,5)) Then
						xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
					Else
						xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
					End If
					If xChkTime > agstrWkTime And xChkTime <= xUpdDate Then
						Redim Preserve agstrShimeOut(2,agErrCnt)
						agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrShimeOut(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = True
					End If
				End If
			End If
		Else
			'◆配送部門◆
			xTemp=""
			'通常ﾁｪｯｸ
			If Not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,0,xUpdShiire(5,xRow),xTemp)) Then
				Exit Function
			End If
			If xTemp<>"" Then
				'締時間またぎﾁｪｯｸ
				If CStr(xTemp) < CStr(mid(agstrWkTime,12,5)) Then
					xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
				Else
					xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
				End If
				If xChkTime > agstrWkTime And xChkTime <= xUpdDate Then
					Redim Preserve agstrShimeOut(2,agErrCnt)
					agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
					agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
					agstrShimeOut(2,agErrCnt) = xTemp
					agErrCnt=agErrCnt+1
					xShimeFlg = True
				End If
			End If
			If xShimeFlg=False Then
				xTemp=""
				'当日ﾁｪｯｸ
				If Not(cfGetHaisoShime(aglngKigyoCd,aglngTenpoCd,aglngChikuCd,xUpdShiire(2,xRow),xToDay,1,xUpdShiire(5,xRow),xTemp)) Then
					Exit Function
				End If
				If xTemp<>"" Then
					'締時間またぎﾁｪｯｸ
					If CStr(xTemp) < CStr(mid(agstrWkTime,12,5)) Then
						xChkTime = Format(dateadd("d",1,agstrWkTime),"yyyy/mm/dd") & " " & xTemp
					Else
						xChkTime = Format(agstrWkTime,"yyyy/mm/dd") & " " & xTemp
					End If
					If xChkTime > agstrWkTime And xChkTime <= xUpdDate Then
						Redim Preserve agstrShimeOut(2,agErrCnt)
						agstrShimeOut(0,agErrCnt) = xUpdShiire(1,xRow)
						agstrShimeOut(1,agErrCnt) = xUpdShiire(3,xRow)
						agstrShimeOut(2,agErrCnt) = xTemp
						agErrCnt=agErrCnt+1
						xShimeFlg = True
					End If
				End If
			End If
		End If

		If xShimeFlg=False Then
			'WKからﾃﾞｰﾀ取得
			xSql = " SELECT 企業CD,店舗CD,部門CD,基点日,食材CD"
			xSql = xSql & ",発注量0,発注量1,発注量2,発注量3,発注量4,発注量5,発注量6"
			xSql = xSql & ",単価,仕入先CD"
			xSql = xSql & ",納品日0,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6"
			xSql = xSql & ",配送部門CD,仕入先名,isNull(営業所CD,0)"
			xSql = xSql & ",科目CD"
			xSql = xSql & ",入数"
			xSql = xSql & " FROM WH_週間発注入力2 "
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql & "  AND 作成日時  = '" & agstrWkTime & "'"
			xSql = xSql & "  AND 部門CD = " & aglngBumonCd 
			xSql = xSql & "  AND 仕入先CD = " & xUpdShiire(1,xRow) 
			xSql = xSql & "  AND 配送部門CD = " & xUpdShiire(2,xRow) 
			xSql = xSql & "  AND 基点日 = '" & xUpdShiire(0,xRow) & "'"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xTemp, xWkData, False)	
				Case SQL_NG
					Call asDisplayMsg(99)
					Exit Function
				Case SQL_SUCCESS
					
					'◆◆◆ ﾄﾗﾝｻﾞｸｼｮﾝ開始 ◆◆◆
					objConn.BeginTrans
					xCommitFlag = False
					For xUpdIdx=0 To UBound(xWkData,2)
						For xIdx = 0 To 6 
							'SQL発行
							xSql = " SELECT 更新日付 FROM H_発注F "
							xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
							xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
							xSql = xSql & "   AND 部門CD = " & aglngBumonCd
							xSql = xSql & "   AND 科目CD = " & xWkData(24,xUpdIdx)
							xSql = xSql & "   AND 仕入先CD = " & xWkData(13,xUpdIdx) 
							xSql = xSql & "   AND 納品日  = '" & Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd") & "'"
							xSql = xSql & "   AND 企業食材CD  = '" & xWkData(4,xUpdIdx) & "'" 
							xSql = xSql & "   AND 発注締ﾌﾗｸﾞ = 0"
							Select Case cfGetSearchData(xSql, xTemp, False)
								Case SQL_SUCCESS
									xSql = "UPDATE H_発注F SET "
									xSql = xSql & "発注数量 = " & xWkData(5+xIdx,xUpdIdx)
									xSql = xSql & ",ﾕｰｻﾞID = '" & agstrUserID & "'"
									xSql = xSql & ",更新日付 = '" & xUpdDate
									xSql = xSql & "',発注金額 = " & xWkData(5+xIdx,xUpdIdx) & "*" & xWkData(25,xUpdIdx) & "*" & xWkData(12,xUpdIdx) & " "	'入数追加
									xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
									xSql = xSql & "   AND 店舗CD = " & aglngTenpoCd
									xSql = xSql & "   AND 部門CD = " & aglngBumonCd
									xSql = xSql & "   AND 科目CD = " & xWkData(24,xUpdIdx)
									xSql = xSql & "   AND 仕入先CD = " & xWkData(13,xUpdIdx) 
									xSql = xSql & "   AND 納品日  = '" & Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd") & "'"
									xSql = xSql & "   AND 企業食材CD  = '" & xWkData(4,xUpdIdx) & "'" 
									xSql = xSql & "   AND 発注締ﾌﾗｸﾞ = 0"
									'SQL実行
									objConn.execute xSql
									'操作ログ出力(更新実行)
									Call asPutUserActionLog_Update(xWkData(4,xUpdIdx), Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd"), xWkData(5+xIdx,xUpdIdx), (CCur(xWkData(5+xIdx,xUpdIdx)) * CCur(xWkData(25,xUpdIdx)) * CCur(xWkData(12,xUpdIdx))), False)
									xCommitFlag = True
									xUpdCount = xUpdCount + 1
								Case SQL_DATA_NONE
									'登録(発注量が0なら登録しない)
									If CInt(xWkData(5+xIdx,xUpdIdx)) > 0 Then	
										xSql = "INSERT INTO H_発注F("
										xSql = xSql & " 企業CD,店舗CD,部門CD,科目CD,仕入先CD,"
										xSql = xSql & " 二次店仕入先CD,本部配送部門CD,発注日,"
										xSql = xSql & " 納品日,企業伝票番号,仕入先伝票番号,"
										xSql = xSql & " 企業食材CD,発注数量,発注締ﾌﾗｸﾞ,"
										xSql = xSql & " 締日時,ﾕｰｻﾞID,更新日付,発注金額,"		'入数追加
										xSql = xSql & " 営業所CD) VALUES("
										xSql = xSql & aglngKigyoCd & "," & aglngTenpoCd & "," 
										xSql = xSql & aglngBumonCd & "," & xWkData(24,xUpdIdx) & ","
										xSql = xSql & xWkData(13,xUpdIdx) & ",0,"
										xSql = xSql & xWkData(21,xUpdIdx) & ",'" & xToDay & "','" & Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd") & "',0,0,'"
										xSql = xSql & xWkData(4,xUpdIdx) & "'," & xWkData(5+xIdx,xUpdIdx) & ",0,Null,'" & agstrUserID & "','" & xUpdDate & "',"
										xSql = xSql & xWkData(5+xIdx,xUpdIdx) & "*" & xWkData(25,xUpdIdx) & "*" & xWkData(12,xUpdIdx) & "," & xWkData(23,xUpdIdx) & ")"
										'SQL実行
										objConn.execute xSql
										'操作ログ出力(更新実行)
										Call asPutUserActionLog_Update(xWkData(4,xUpdIdx), Format(DateAdd("d",xIdx,xWkData(3,xUpdIdx)),"yyyy/mm/dd"), xWkData(5+xIdx,xUpdIdx), (CCur(xWkData(5+xIdx,xUpdIdx)) * CCur(xWkData(25,xUpdIdx)) * CCur(xWkData(12,xUpdIdx))), True)
										xCommitFlag = True
										xUpdCount = xUpdCount + 1
									End If
							End Select

							If err<>0 Then
								'◆◆◆ ロールバック ◆◆◆
								objConn.RollbackTrans
								'操作ログ出力(ロールバック)
								Call asPutUserActionLog("ロールバック")
								Call asDisplayMsg(99)
								Exit Function
							End If
						Next
					Next
					
					'◆◆◆ コミット ◆◆◆
					objConn.CommitTrans
					'操作ログ出力(コミット)
					If xCommitFlag Then
						Call asPutUserActionLog("コミット")
					End If
			End Select	
		End If	
	Next
	'▲▲▲▲▲▲▲▲▲▲ 仕入先(営業所、配送部門)別ループ ▲▲▲▲▲▲▲▲▲▲
	
	'操作ログ出力(更新終了)
	Call asPutUserActionLog_Update_End(xUpdCount)
	
	'H_発注Fのデータと同期がとれなくなる時があるのでワークを削除する
	xSql = "DELETE FROM WH_週間発注入力2 "
	xSql = xSql & "WHERE (SESSIONID = '" & agstrSessionID & "') "
	xSql = xSql & "AND (作成日時 = '" & agstrWkTime & "') "
	objConn.execute(xSql)
	If err <> 0 Then
		Call asDisplayMsg(99)
		Exit Function
	End If

	'DB接続解除
	Call cfCloseDatabase
	
'☆☆☆　Satus表示　☆☆☆☆
	For xRow=xStaCnt To 19
		Call csSetPGSTATUS_Bar(1)
	Next
'☆☆☆　Satus表示　☆☆☆☆

	If agErrCnt > 0 Then
		Call asDisplayMsg(11)
	Else
		afUpdateHacchuF = True	'戻値設定
	End If

End Function
%>

<%
Function afGetWK() 
'************************************************************************
'*  関数名　　: afGetWK()
'*  機能概要　: 表示用ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功、False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'*			  : 
'************************************************************************
	Dim xSql			'SQL
	Dim xWhere			'WHERE文
	Dim xJoin			'発注分類JOIN
	Dim xYusen			'優先順位
	Dim xJoinCalc		'計算食材JOIN
	Dim xPageHoukou

	afGetWK = False
	
	xPageHoukou = 0
	if Request("hidPageHoukou") <> "" then
		xPageHoukou = Request("hidPageHoukou")
	end if

	'JOIN,WHERE文作成
	if aglngHBunruiCd <> "0" then
	'発注分類CDによる絞込み
		if left(aglngHBunruiCd,1) = "G" then
		'業態ｵｰﾀﾞﾌﾞｯｸ
			xJoin = " LEFT JOIN M_店舗 "
			xJoin =	xJoin & "   ON WH_週間発注入力2.企業CD = M_店舗.企業CD "
			xJoin =	xJoin & "  AND WH_週間発注入力2.店舗CD = M_店舗.店舗CD "
			xJoin =	xJoin & " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ "
			xJoin =	xJoin & "   ON WH_週間発注入力2.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND M_店舗.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD "
			xJoin =	xJoin & "  AND WH_週間発注入力2.食材CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xJoin =	xJoin & "  AND M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & right(aglngHBunruiCd,len(aglngHBunruiCd)-1)
			xWhere = " AND M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusen = " M_業態ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
		else
			xJoin = " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ "
			xJoin =	xJoin & "   ON WH_週間発注入力2.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD "
			xJoin =	xJoin & "  AND WH_週間発注入力2.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD "
			xJoin =	xJoin & "  AND WH_週間発注入力2.食材CD = M_ｵｰﾀﾞﾌﾞｯｸ.食材CD "
			xJoin =	xJoin & "  AND M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = " & aglngHBunruiCd
			xWhere = " AND M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 IS Not NULL"
			xYusen = " M_ｵｰﾀﾞﾌﾞｯｸ.優先順位 "
		end if
	else
		xYusen = "WH_週間発注入力2.企業CD"
	end if

	'検索対象が計算分のみの場合、計算値セット済み食材のみ抽出
	if agintSearch="1" then
		xJoinCalc = " INNER JOIN (SELECT H_ﾒﾆｭｰ予測訂正F.企業CD,H_ﾒﾆｭｰ予測訂正F.店舗CD,"
		xJoinCalc = xJoinCalc & "            H_ﾒﾆｭｰ予測訂正F.企業食材CD "
		xJoinCalc = xJoinCalc & "            FROM H_ﾒﾆｭｰ予測訂正F "
		xJoinCalc = xJoinCalc & "            LEFT JOIN VM_企業店舗食材 "
		xJoinCalc = xJoinCalc & "            ON H_ﾒﾆｭｰ予測訂正F.企業CD = VM_企業店舗食材.企業CD"
		xJoinCalc = xJoinCalc & "            AND H_ﾒﾆｭｰ予測訂正F.店舗CD = VM_企業店舗食材.店舗CD"
		xJoinCalc = xJoinCalc & "            AND H_ﾒﾆｭｰ予測訂正F.企業食材CD = VM_企業店舗食材.企業食材CD"
		xJoinCalc = xJoinCalc & "              LEFT JOIN M_大分類 "
		xJoinCalc = xJoinCalc & "              ON VM_企業店舗食材.企業CD = M_大分類.企業CD"
		xJoinCalc = xJoinCalc & "              AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
		xJoinCalc = xJoinCalc & "            WHERE H_ﾒﾆｭｰ予測訂正F.企業CD = " & aglngKigyoCd
		xJoinCalc = xJoinCalc & "            AND H_ﾒﾆｭｰ予測訂正F.店舗CD = " & aglngTenpoCd 
		xJoinCalc = xJoinCalc & "            AND H_ﾒﾆｭｰ予測訂正F.部門CD = " & aglngBumonCd
		xJoinCalc = xJoinCalc & "            AND H_ﾒﾆｭｰ予測訂正F.納品日 BETWEEN '" & Format(agstrBaseDay,"yyyy/mm/dd") & "'" 
		xJoinCalc = xJoinCalc & "                AND '" & Format(DateAdd("d",6,agstrBaseDay),"yyyy/mm/dd") & "'" 
		'科目追加
		xJoinCalc = xJoinCalc & "            AND (H_ﾒﾆｭｰ予測訂正F.科目CD = " & aglngKamokuCd
		xJoinCalc = xJoinCalc & "            OR  (H_ﾒﾆｭｰ予測訂正F.科目CD = 0"
		xJoinCalc = xJoinCalc & "                AND M_大分類.科目CD = " & aglngKamokuCd & ")) "
		xJoinCalc = xJoinCalc & "            GROUP BY H_ﾒﾆｭｰ予測訂正F.企業CD,H_ﾒﾆｭｰ予測訂正F.店舗CD,"
		xJoinCalc = xJoinCalc & "            H_ﾒﾆｭｰ予測訂正F.企業食材CD "
		xJoinCalc = xJoinCalc & "   ) AS H_ﾒﾆｭｰ予測訂正F"
		xJoinCalc = xJoinCalc & "    ON WH_週間発注入力2.企業CD = H_ﾒﾆｭｰ予測訂正F.企業CD "
		xJoinCalc = xJoinCalc & "   AND WH_週間発注入力2.店舗CD = H_ﾒﾆｭｰ予測訂正F.店舗CD "
		xJoinCalc = xJoinCalc & "   AND WH_週間発注入力2.食材CD = H_ﾒﾆｭｰ予測訂正F.企業食材CD "
	end if
	
	'WHERE文作成
	if aglngBunruiCd <> "NOSELECT" then
		xWhere = xWhere & " AND WH_週間発注入力2.大分類CD = " & aglngBunruiCd
	end if		
	if ccur(aglngGyosyaCd) <> 0 then
		'仕入先か配送部門か判断
		if agstrHaisoKbn = 1 then	'配送部門への発注
			xWhere = xWhere & " AND WH_週間発注入力2.配送部門CD = " & aglngGyosyaCd
		else						'仕入先への発注
			xWhere = xWhere & " AND WH_週間発注入力2.仕入先CD = " & aglngGyosyaCd
		end if
	end if
	if Request("hidZumi")="1" then
		xWhere = xWhere & " AND (発注量0+発注量1+発注量2+発注量3+発注量4+発注量5+発注量6) <> 0" 
	end if
	
	xSql = " SELECT WH_週間発注入力2.企業CD,WH_週間発注入力2.店舗CD,WH_週間発注入力2.部門CD,基点日, "
	xSql = xSql & "WH_週間発注入力2.食材CD,食材名,WH_週間発注入力2.規格,入数,発注量0,発注量1,発注量2, "
	xSql = xSql & "発注量3,発注量4,発注量5,発注量6,前週累計,単価,金額,WH_週間発注入力2.仕入先CD,仕入先名, "
	xSql = xSql & "WH_週間発注入力2.大分類CD,大分類名,WH_週間発注入力2.発注単位,開始日,終了日, "
	xSql = xSql & "(発注量0+発注量1+発注量2+発注量3+発注量4+発注量5+発注量6), "
	xSql = xSql & "(SELECT SUM(食材計.金額) FROM (SELECT 金額 FROM WH_週間発注入力2" & xJoin & xJoinCalc
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'" & xWhere
	xSql = xSql & " GROUP BY WH_週間発注入力2.食材CD,金額) 食材計) AS 金額計, "
	xSql = xSql & "納品日0,納品日1,納品日2,納品日3,納品日4,納品日5,納品日6,WH_週間発注入力2.業者食材CD, "
	xSql = xSql & "単位1.単位名称 AS 在庫単位,VM_企業店舗食材.発注入数,単位2.単位名称 AS 発注単位 "
	'--- 在庫数を表示する設定の場合、在庫数を表示
	if agintZaikoHyouziKbn = "1" then
		xSql = xSql & ", WH_週間発注入力2.在庫数 "
	end if
	xSql = xSql & "FROM WH_週間発注入力2 " & xJoin & " "

	xSql = xSql & "LEFT JOIN VM_企業店舗食材 "
	xSql = xSql & " ON  WH_週間発注入力2.企業CD = VM_企業店舗食材.企業CD "
	xSql = xSql & " AND WH_週間発注入力2.店舗CD = VM_企業店舗食材.店舗CD "
	xSql = xSql & " AND WH_週間発注入力2.食材CD = VM_企業店舗食材.企業食材CD "
	xSql = xSql & "LEFT JOIN M_単位 単位1 "
	xSql = xSql & " ON  VM_企業店舗食材.単価単位 = 単位1.単位CD "
	xSql = xSql & "LEFT JOIN M_単位 単位2 "
	xSql = xSql & " ON  VM_企業店舗食材.発注単位 = 単位2.単位CD "

	xSql = xSql & xJoinCalc

	xSql = xSql & "WHERE WH_週間発注入力2.SESSIONID = '" & agstrSessionID & "' "
	xSql = xSql & "  AND 作成日時 = '" & agstrWkTime & "'" & xWhere & " "
'	'計算値セット検索、且つ検索対象が計算分のみの場合、計算値セット済み食材のみ抽出
'	if Request("hidZumi")="2" and agintSearch="1" then
'		xSql = xSql & "  AND (発注量0+発注量1+発注量2+発注量3+発注量4+発注量5+発注量6) > 0 "
'	end if

'	agintSort = Request("rdoSort")						'ソート順
	xSql = xSql & "ORDER BY " & xYusen & ",WH_週間発注入力2.大分類CD,WH_週間発注入力2.食材CD, "
	xSql = xSql & "WH_週間発注入力2.仕入先CD,WH_週間発注入力2.業者食材CD "
	
	agstrHyojiResult = cfMkSearchTbl(xSql,xPageHoukou,agintHyojiKensu,aglngRecNum,aglngRecCnt,agstrWkData,true)
	
	if agstrHyojiResult=SQL_NG or agstrHyojiResult = SQL_DATA_NONE then
		call asDisplayMsg(agstrHyojiResult)
		exit function
	end if
		
	afGetWK = true
	
end function
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: pMsgCd:ﾒｯｾ-ｼﾞｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apstrMsg	'ｴﾗｰﾒｯｾｰｼﾞ
Dim apstrJava	'Java
Dim apstrHTML	'apstrHTML
Dim xIdx		'ｶｳﾝﾀ

%>
<script Language="JavaScript">
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp"
	parent.fraTitle.varGamenFlg=false;
}	

function afOnloadDefault()
{
	parent.fraKensaku.document.frmKensaku.hidWkTime.value = '';
	parent.fraTitle.varUpdFlg=false;
}

function ChkKoushin1()
{
	return true;	
}

history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>
<%
'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F
'☆☆☆　Satus表示　☆☆☆☆
	select case pMsgCd
	case 1
		apstrMsg = "発注データを確かに更新しました"
		apstrJava = "afOnloadDefault();alert('更新されました')"
	case 5
		apstrMsg = "更新するデータがありませんでした"
	case 10
		apstrMsg = "他ユーザからの更新がありました<br>	検索からやり直してください"
		apstrJava = "afOnloadDefault();"
	case 11
		apstrMsg = "下記の仕入先が締時間を過ぎました<br>検索からやり直してください"
		apstrJava = "afOnloadDefault();"
	case 12
		apstrMsg = "日付をまたいでの入力はできません<br>検索からやり直してください"
		apstrJava = "afOnloadDefault();"
	case 20
		apstrMsg = "仕入先関連マスタに必要なデータが存在しませんでした"
	case 21
		apstrMsg = "仕入先関連マスタが変更されています<br>	検索からやり直してください"
	case SQL_DATA_NONE
		apstrMsg = "検索データはありませんでした"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

	'HTML作成
	%>
	<body onload="CommandRedrawNone();frmNull.submit();idStatus.innerText='';<%=apstrJava%>">
	<table width="100%" height="100%"><tr><td valign="center">
	<table width="100%">
	<tr>
		<td align="center">
		<form action="../null.asp" method="post" name="frmNull" target="fraChangePage"></form>
		<strong><font color="red"><%=apstrMsg%></font></strong>
		</td></tr>
<%
	if pMsgCd = 11 then
%>
		<tr><td align="center">
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=ORDER_TABLE_BORDERCOLOR%>" bordercolordark="<%=ORDER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ORDER_TABLE_BORDERCOLORLIGHT%>">
		<tr Height="23px">
			<td width="70px" bgcolor="<%=ORDER_TABLE_TITLE%>">
				<font color="white">仕入先ｺｰﾄﾞ</font></td>
			<td width="230px" bgcolor="<%=ORDER_TABLE_TITLE%>">
				<font color="white">仕入先名称</font></td>
			<td width="100px" bgcolor="<%=ORDER_TABLE_TITLE%>">
				<font color="white">締時間</font></td></tr>
<%
		for xIdx = 0 to Ubound(agstrShimeOut,2)
%>
		<tr Height="23px">
			<td align="right"  bgcolor="<%=ORDER_TABLE_FIELD%>"><%=agstrShimeOut(0,xIdx)%></td>
			<td align="left"   bgcolor="<%=ORDER_TABLE_FIELD%>"><%=agstrShimeOut(1,xIdx)%></td>
			<td align="center" bgcolor="<%=ORDER_TABLE_FIELD%>"><%=agstrShimeOut(2,xIdx)%></td></tr>
<%
		next
%>
		</table></td></tr>
<%
	end if
%>
	</td></tr></table></td></tr></table>
</body>
</html>
	
<%
End Sub
%>

<%
function afNull(xNumber)
'************************************************************************
'*  関数名　　: afNull() 
'*  版数　　　: 001
'*  機能概要　: ZEROｻﾌﾟﾚｽ
'*  引数　　　: 数値
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
	if ccur(xNumber)=0 then
		afNull=""
	else
		afNull=xNumber
	end if
	
end function
%>

<%
function afZero(xString)
'************************************************************************
'*  関数名　　: afZero() 
'*  版数　　　: 001
'*  機能概要　: ZEROｾｯﾄ
'*  引数　　　: 数値
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/03/21 Ver 001 版数を001とする  by toho大森
'************************************************************************
	if isNull(xString) or xString="" then
		afZero=0
	else
		afZero=xString
	end if
	
end function
%>

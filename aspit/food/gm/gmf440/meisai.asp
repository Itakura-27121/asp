<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 業者食材単価マスタの明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/26 Ver 001 版数を001とする  by 白石
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2001/12/13 Ver 003 相場品区分によるチェック方法変更　by 宮城
'*				  : 2005/08/10 Rev5.8.20 検索条件追加対応 by 安倍
'*                : 2005/09/14 Rev5.8.20 登録日付未設定レコードも明細表示対象にする by 安倍
'*                : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'*                : Rev 19.3.28  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*                : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*                : Rev 23.05.24 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 山下
'************************************************************************
%>
<HTML>
<HEAD>

<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<%

	call csFuncIsBlank
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkZenkaku
	call csFuncIsNumeric
%>
//開始日妥当チェック
function KaisibiChk()
{
	var apstrRet;

	//新単価開始日妥当チェック
	<% csChkDate "parent.fraKensaku.frmSearch.DataFrom_Year", _
			     "parent.fraKensaku.frmSearch.DataFrom_Month", _
			     "parent.fraKensaku.frmSearch.DataFrom_Day" %>
			     
	apstrTo = parent.fraKensaku.frmSearch.DataFrom_Year.value + parent.fraKensaku.frmSearch.DataFrom_Month.value + parent.fraKensaku.frmSearch.DataFrom_Day.value;
	apstrFrom = document.frmMeisai.hidToNen.value + document.frmMeisai.hidToTuki.value + document.frmMeisai.hidToHi.value;

	if ( apstrFrom > apstrTo){
		apstrRet = confirm("新単価開始日に過去日付が設定されています。" + "\r" + "よろしいですか？");
		if (apstrRet == false){
			return false;
		}
		
	}

	return true;
}

//店舗毎単価使用区分=1の存在チェック
function afChkKubunOne(){
	Dim xSql
	Dim xParameterList

	agintTenpoFlg = 0;
	afChkKubunOne = false;
	Set xParameterList = New ParameterList
	
	'SQL文
	xStr ="select * from M_企業仕入先" 
	xStr = xStr & " where exists select * from M_企業仕入先"
	xStr = xStr & " where M_企業仕入先.仕入先CD = ?"
	xStr = xStr & " and 店舗毎単価使用区分 = 1"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)

	Select Case cfIsExistData_Param(xSql, xParameterList , "afChkKubunOne(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_SUCCESS
		agintTenpoFlg = 1;
	    afChkKubunOne = true;
	Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
	End Select 
	
	Set xParameterList = Nothing
}

//店舗毎単価設定サブウィンドウを表示
function afOpenTenpoSubWin(ByVal apSyokuzaiId, ByVal apSyokizaiName, ByVal apKikaku, Byval apSoubahin, ByVal apTankaFromDate){
	Dim option;
	Dim url;
	
	<%
		url = 'pop.asp?hidSyokuzaiId=' + apSyokuzaiId;
		url = url + 'hidSyokuzaiName=' + apSyokizaiName;
		url = url + 'hidKikaku=' + apKikaku;
		url = url + 'hidSoubahin=' + apSoubahin;
		url = url + 'hidTankaFromDate=' + apTankaFromDate;
	%>
	
	frmTenpoSubWin.hidSyokuzaiId.value = apSyokuzaiId;
	frmTenpoSubWin.hidSyokuzaiName.value = apSyokizaiName;
	frmTenpoSubWin.hidKikaku.value = apKikaku;
	frmTenpoSubWin.hidSoubahin.value = apSoubahin;
	frmTenpoSubWin.hidTankaFromDate.value = apTankaFromDate
	
	
	option = 'width=580,height=620,scrollbars=yes';
	option = option + ',toolbar=no,menubar=no';
	option = option + ',status=no,location=no,resizable=yes';
	
	subWin = window.open("",'subWindow',option);
	frmTenpoSubWin.submit();

}

//更新データチェック
function afChkMaisai()
{
	var apintIdx;
	var apintKousin;
	var apstrRet;
	var apstrHonbuTan
	var apstrTenpoTan
	var apFlg=0;
	
	apintKousin = 0;
	if (document.frmMeisai.hidDispCnt.value == 1)
	{
		if (((document.frmMeisai.txtHonbuTanKa.value!="") && (document.frmMeisai.txtTenpoTanKa.value==""))
			|| ((document.frmMeisai.txtTenpoTanKa.value!="") && (document.frmMeisai.txtHonbuTanKa.value=="")))
				{alert("両方の売価を設定して下さい");
				return false;}
		//本部売価
		if ((document.frmMeisai.txtHonbuTanKa.value != "") && (document.frmMeisai.txtHonbuTanKa.value != null))
		{
			if (afChkNumber(frmMeisai.txtHonbuTanKa,'本部売価',7,2,10,false,frmMeisai.hidSoubaKbn,1)==false)
			{	
				return false;
			}
			if (parseFloat(document.frmMeisai.txtHonbuTanKa.value) != parseFloat(document.frmMeisai.hidHonbuTanKa.value))
			{
				apintKousin = 1;
				document.frmMeisai.hidUpData1.value = 1;
				document.frmMeisai.hidUpData2.value = 1;
			}
		}
		//店舗単価
		if ((document.frmMeisai.txtTenpoTanKa.value != "") && (document.frmMeisai.txtTenpoTanKa.value != null))
		{
			if (afChkNumber(frmMeisai.txtTenpoTanKa,'店舗単価',7,2,10,false,frmMeisai.hidSoubaKbn,0)==false)
			{
				return false;
			}
			if (parseFloat(document.frmMeisai.txtTenpoTanKa.value) != parseFloat(document.frmMeisai.hidTenpoTanKa.value))
			{
				apintKousin = 1;
				document.frmMeisai.hidUpData2.value = 1;
				document.frmMeisai.hidUpData1.value = 1;
			}
		}

	}
	else
	{ 
		apintIdx = 0;
		while (apintIdx < document.frmMeisai.hidDispCnt.value )
		{
			if (((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value==""))
				|| ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value=="")))
					{apFlg=1;}
			//本部売価
			if ((document.frmMeisai.txtHonbuTanKa[apintIdx].value != "") && (document.frmMeisai.txtHonbuTanKa[apintIdx].value != null))
			{
				if (afChkNumber(frmMeisai.txtHonbuTanKa[apintIdx],'本部売価',7,2,10,false,frmMeisai.hidSoubaKbn[apintIdx],1)==false)
				{	
					return false;
				}
				if (parseFloat(document.frmMeisai.txtHonbuTanKa[apintIdx].value) != parseFloat(document.frmMeisai.hidHonbuTanKa[apintIdx].value))
				{
					apintKousin = 1;
					document.frmMeisai.hidUpData1[apintIdx].value = 1;
					document.frmMeisai.hidUpData2[apintIdx].value = 1;
				}
			}
			//店舗単価
			if ((document.frmMeisai.txtTenpoTanKa[apintIdx].value != "") && (document.frmMeisai.txtTenpoTanKa[apintIdx].value != null))
			{
				if (afChkNumber(frmMeisai.txtTenpoTanKa[apintIdx],'店舗単価',7,2,10,false,frmMeisai.hidSoubaKbn[apintIdx],0)==false)
				{
					return false;
				}
				if (parseFloat(document.frmMeisai.txtTenpoTanKa[apintIdx].value) != parseFloat(document.frmMeisai.hidTenpoTanKa[apintIdx].value))
				{
					apintKousin = 1;
					document.frmMeisai.hidUpData1[apintIdx].value = 1;
					document.frmMeisai.hidUpData2[apintIdx].value = 1;
				}
			}
		
			apintIdx = apintIdx + 1;
		}
	}
	if (apintKousin == 1){
		apstrRet = confirm("新単価開始日『" + parent.fraKensaku.frmSearch.DataFrom_Year.value + "/" 
					+ parent.fraKensaku.frmSearch.DataFrom_Month.value + "/"
					+ parent.fraKensaku.frmSearch.DataFrom_Day.value + "』で更新後、改頁します。" + "\r" + "よろしいですか？");
		if (apstrRet == true)
		{
			if (KaisibiChk() == false)
				return false;
			if ((apFlg==1)==true){alert("両方の売価を設定して下さい");return false;}
			document.frmMeisai.hidKousin.value = 1;
		}
		else
			document.frmMeisai.hidKousin.value = 0;
	}
	document.frmMeisai.hidFromNen.value = parent.fraKensaku.frmSearch.DataFrom_Year.value;
	document.frmMeisai.hidFromTuki.value = parent.fraKensaku.frmSearch.DataFrom_Month.value;
	document.frmMeisai.hidFromHi.value = parent.fraKensaku.frmSearch.DataFrom_Day.value;
	frmMeisai.submit();
	return true;
}

//数値チェック
function afChkNumber(apCtlNm,agstrMsg,aglngKeta,aglngKeta1,aglngKeta2,apblnBlk,apSouba,apKubun)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	csFuncToHankaku(apCtlNm);											//全角⇒半角
	if (aglngKeta1 == 0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
	}
	else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};		//桁数チェック
	if (apSouba.value!=2 && apCtlNm.value==0){
		alert("相場品(通常),通常品の食材は単価を設定してください");
		apCtlNm.focus();
		return false;}
	else{
		if (apSouba.value==2 && apCtlNm.value==0 && apKubun==0){
			alert("相場品の食材は店舗単価を設定してください");
			apCtlNm.focus();
			return false;}
		}
	
}
//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}
//フォーカスセット
function afSet_Focus()
{
	if (document.frmMeisai.hidDispCnt.value == 1){
		document.frmMeisai.txtHonbuTanKa.focus();
	}else{
		document.frmMeisai.txtHonbuTanKa[0].focus();
	} 
}
// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
// add-sta 2005/09/20 by H.Abe
	ajDisable(true);
// add-end 2005/09/20 by H.Abe
	document.frmMeisai.hidKensakuHoukou.value = 1;
	document.frmMeisai.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.frmMeisai.submit();
}

-->
</script>

</HEAD>

<%
    '■定数宣言
    '--自動承認区分--
    Const P_CON_AUTOAPPROVE_KUBUN_NONE          = 0  '承認なし
    Const P_CON_AUTOAPPROVE_KUBUN_SHINKI_ONLY   = 1  '承認あり（新規のみ）
    Const P_CON_AUTOAPPROVE_KUBUN_KOUSHIN_ONLY  = 2  '承認あり（更新のみ）
    Const P_CON_AUTOAPPROVE_KUBUN_BOTH          = 3  '承認あり（新規食材・更新食材両方'--承認区分
    '--承認区分--
    Const P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI       = 0    '未承認（新規）
    Const P_CON_SHONIN_KUBUN_UNAPPROVED_KOUSHIN      = 1    '未承認（更新）
    Const P_CON_SHONIN_KUBUN_APPROVED                = 2    '承認済
    'Const P_CON_SHONIN_KUBUN_PENDING_REJECT          = 8    '却下保留
    'Const P_CON_SHONIN_KUBUN_REJECTED                = 9    '却下
     
    
    '■変数宣言
    Dim apblnConst_DebugMode    'デバッグモード
    Dim apblnAutoApproveFlg     '自動承認ﾌﾗｸﾞ

	Dim agvalTblData()		    '検索結果データ
	Dim agintRcdNum			    'レコードナンバー
	Dim agintRcdCnt			    '検索データ総数
	Dim agintResultFlg          '検索結果フラグ
	Dim agstrKensakuNm		    '検索条件名称
	Dim agstrSQL			    'SQL文
	Dim agintKensakuHoko	    '検索方向
	Dim agstrMeisaiData		    '明細データ
	Dim agstrSysDate		    'システム日付
	Dim agintDispCnt		    '表示明細数
	Dim agintMode			    '更新モード
	Dim agintTenpoFlg			'店舗毎単価表示フラグ
	
    Dim agstrFromDate		    '抽出条件：日付ＦＲＯＭ
    Dim agstrKigyo			    '抽出条件：企業ＣＤ
    Dim agstrKensu			    '抽出条件：画面表示明細数
	Dim agstrUpData1()
	Dim agstrUpData2()
	
	Dim aglngRecCnt			    '更新件数

	Dim agstrSyokuzaiCodeFrom	'抽出条件: 食材コード開始値
	Dim agstrSyokuzaiCodeTo		'抽出条件: 食材コード終了値
	Dim agstrSyokuzaiName		'抽出条件: 食材名称
	Dim agintTankaTekiyouKbn	'抽出条件: 単価適用区分
	
	apblnConst_DebugMode = False
	'apblnConst_DebugMode = True

	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'*            : 2005/08/10 Rev5.8.10 検索条件追加対応 by 安倍
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'システム日付取得
	agstrSysDate=cfSetDatetime()
	
    agstrFromDate = Request("hidFromNen") & "/" & right("00" & Request("hidFromTuki"),2) & "/" & right("00" & Request("hidFromHi"),2)
    agstrKigyo = Request("hidKigyo")
    agstrKensu = Request("hidKensu")
	agintDispCnt = Request("hidDispCnt")
	agintMode = Request("hidMode")
	
	agstrSyokuzaiCodeFrom = Request("hidSyokuzaiCodeFrom")
	agstrSyokuzaiCodeTo   = Request("hidSyokuzaiCodeTo")
	agstrSyokuzaiName     = Request("hidSyokuzaiName")
	agintTankaTekiyouKbn  = Request("hidTankaTekiyouKbn")

	if Request("hidKousin") = 1 then
	'更新処理
		if asUpData() = false	then
			exit sub
		end if
	end if
	if agintMode = 0 then
		'明細表示
		call afGetData
	end if
end sub
%>

<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: M_業者企業食材よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'*  更新履歴　: 2001/05/18 Ver 002 SQL文に単価アンマッチ時を追加  by 田中
'*  更新履歴　: 2005/08/10 Rev5.8.10 検索条件追加対応 by 安倍
'*  更新履歴　: 2023/05/26 Rev23.5.26 M_業者企業食材_店舗毎の食材IDを取得
'************************************************************************

	'検索開始レコード位置設定 
	agintRcdNum = Request("hidRcdNumber")
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0


	'SQL文作成
	agstrSQL = "SELECT 業者食材CD,業者食材名称,規格,業者新単価開始日,業者本部旧売価,業者本部新売価,業者店舗旧売価,業者店舗新売価,M_業者企業食材.企業CD,"
	agstrSQL = agstrSQL & "CASE WHEN (業者本部旧売価<>本部旧売価 OR 業者本部新売価<>本部新売価 OR 業者店舗旧売価<>店舗旧売価 OR 業者店舗新売価<>店舗新売価) "
	agstrSQL = agstrSQL & "THEN 'UNMATCH' ELSE 'MATCH' END,企業略称,相場品区分,M_業者企業食材.食材ID "
	agstrSQL = agstrSQL & ", CASE WHEN 業者店舗旧単価適用区分 IS NULL THEN '2' ELSE 業者店舗旧単価適用区分 END "
	agstrSQL = agstrSQL & ", CASE WHEN 業者店舗新単価適用区分 IS NULL THEN '2' ELSE 業者店舗新単価適用区分 END "
'' upd-sta 2005/09/14 by 安倍 仕様変更対応
	agstrSQL = agstrSQL & ", 登録ﾕｰｻﾞID "
	agstrSQL = agstrSQL & ", M_業者企業食材_店舗毎.食材ID "
'' upd-end 2005/09/14 by 安倍 仕様変更対応
	agstrSQL = agstrSQL & "FROM M_業者企業食材 LEFT JOIN M_企業 ON M_業者企業食材.企業CD = M_企業.企業CD "
	agstrSQL = agstrSQL & "LEFT JOIN (SELECT DISTINCT 食材ID FROM M_業者企業食材_店舗毎) M_業者企業食材_店舗毎 ON M_業者企業食材.食材ID = M_業者企業食材_店舗毎.食材ID WHERE "
'' upd-sta 2005/09/14 by 安倍 仕様変更対応 : 登録ユーザID未設定時も表示対象に加える
	agstrSQL = agstrSQL & "業者CD = " & Session("wk_ComCD") & " AND 諸口区分=0 " 
''	agstrSQL = agstrSQL & "業者CD = " & Session("wk_ComCD") & " AND not (登録ﾕｰｻﾞID is null) AND 諸口区分=0 " 
'' upd-end 2005/09/14 by 安倍 仕様変更対応
	IF agstrKigyo <> "NOSELECT" THEN
		agstrSQL = agstrSQL & " AND M_業者企業食材.企業CD = " & agstrKigyo
	END IF
	agstrSQL = agstrSQL & " AND (M_業者企業食材.業者店舗旧単価適用区分 = " & agintTankaTekiyouKbn
	agstrSQL = agstrSQL & " OR M_業者企業食材.業者店舗新単価適用区分 = " & agintTankaTekiyouKbn & ") "
	If agstrSyokuzaiCodeFrom <> "" Then
		agstrSQL = agstrSQL & " AND M_業者企業食材.業者食材CD >= '" & agstrSyokuzaiCodeFrom & "' "
	End If
	If agstrSyokuzaiCodeTo <> "" Then
		agstrSQL = agstrSQL & " AND M_業者企業食材.業者食材CD <= '" & agstrSyokuzaiCodeTo & "' "
	End If
	If agstrSyokuzaiName <> "" Then
		agstrSQL = agstrSQL & " AND M_業者企業食材.業者食材名称 LIKE '%" & agstrSyokuzaiName & "%' "
	End If
	agstrSQL = agstrSQL & " ORDER BY M_業者企業食材.業者食材CD"
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agstrKensu,agintRcdNum,agintRcdCnt,agvalTblData,true)
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asNullHTML
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asDelHTML
	'HTML文作成
	case SQL_NG
		call asErrorHTML
	case else
		call asEditHTML
	end select
	
end sub
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'*  更新履歴　: 2001/05/18 Ver 002 単価アンマッチ時のbgcolor変更  by 田中
'*  更新履歴　: 2005/08/10 Rev5.8.10 検索条件追加対応 by 安倍
'*            : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*            : Rev 23.05.24 店舗毎単価の項目追加 by 山下
'************************************************************************
	Dim apintI			'ループカウンタ
	Dim apstrColor		'bgcolor
	Dim xTemp
	Dim xIndex
	Dim apOldHonbuTanka
	Dim apOldTenpoTanka
	Dim apOldTankaTekiyouKbn
	Dim apNewHonbuTanka
	Dim apNewTenpoTanka
	Dim apNewTankaTekiyouKbn
	
	'HTML作成
	%>
	<BODY onload="CommandRedrawOK();afSet_Focus();">

	<CENTER>
	
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
<!--	<div id="Layer_Top" style="position:absolute; width:970px; z-index:2;top: 5px; left: 0px;"> -->
	<!--ボタン・件数部-->
<!--	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="740px"> -->
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>
			<TD width="20%">　</TD>

	<%	select case agintResultFlg
			'ボタン表示なし
			case BUTTON_NONE %>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
				<TR>
					<TD width="25%">　
						<LABEL style="WIDTH: 75px" width="75px"> </LABEL>			
					</TD>
					<TD width="50%">
						<TABLE width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
							bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
							bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
							bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
								
							<TD NOWRAP ALIGN="center" bgcolor="<% =MASTER_TABLE_TITLE %>" height="21px">
								<FONT color="white">件数：</FONT>
								<FONT color="white"><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color="white">件</FONT>
							<%	Call asCreateSelectPageHTML() %>
								<FONT color="white">
								（<% = agintRcdNum / cint(agstrKensu) + 1%> / <% = (agintRcdCnt + cint(agstrKensu) - 1) \ cint(agstrKensu) %>ページ）
								</FONT>
							</TD>
						</TABLE>	
					</TD>
					<TD width="25%">　</TD>
				</TR>
			</TABLE>			
	<%	'最後のページのときの処理
		case BUTTON_BACK %>		
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
				<TR>
					<TD  width="25%" align="right">　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width="75px" 
							onclick="frmMeisai.hidKensakuHoukou.value=2;ajDisable(true);afChkMaisai();">
					</TD>
					<TD width="50%" align="center">
						<TABLE width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
							bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
							bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
							bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<TR>		
								<TD NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
									<FONT color="white">件数：</FONT>
									<FONT color="white"><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color="white">件</FONT>
								<%	Call asCreateSelectPageHTML() %>
									<FONT color="white">
									（<% = agintRcdNum / cint(agstrKensu) + 1%> / <% = (agintRcdCnt + cint(agstrKensu) - 1) \ cint(agstrKensu) %>ページ）
									</FONT>
								</TD>
							</TR>
						</TABLE>	
					</TD>
					<TD width="25%" align="left"></TD>
				</TR>
			</TABLE>			
	<%	'途中のページのときの処理
		case BUTTON_BOTH %>	
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
				<TR>
					<TD width="25%" align="right">　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width="75px" 
							onclick="frmMeisai.hidKensakuHoukou.value=2;ajDisable(true);afChkMaisai();">
					</TD>
					<TD width="50%" align="center">
						<TABLE width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
							bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
							bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
							bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<TR>		
								<TD NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
									<FONT color="white">件数：</FONT>
									<FONT color="white"><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color="white">件</FONT>
								<%	Call asCreateSelectPageHTML() %>
									<FONT color="white">
									（<% = agintRcdNum / cint(agstrKensu) + 1%> / <% = (agintRcdCnt + cint(agstrKensu) - 1) \ cint(agstrKensu) %>ページ）
									</FONT>
								</TD>
							</TR>	
						</TABLE>	
					</TD>
					<TD width="25%" align="left">
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width="75px" 
						onclick="frmMeisai.hidKensakuHoukou.value=1;ajDisable(true);afChkMaisai();">
					</TD>
				</TR>
			</TABLE>			
	<%	'最初のページのときの処理
		case BUTTON_NEXT %>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
				<TR>
					<TD width="25%" align="right">　
						<LABEL style="WIDTH: 75px" width="75px"></LABEL>
					</TD>
					<TD width="50%" align="center">
						<TABLE width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
							bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
							bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
							bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
							<TR>			
								<TD NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
									<FONT color="white">件数：</FONT>
									<FONT color="white"><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color="white">件</FONT>
								<%	Call asCreateSelectPageHTML() %>
									<FONT color="white">
									（<% = agintRcdNum / cint(agstrKensu) + 1%> / <% = (agintRcdCnt + cint(agstrKensu) - 1) \ cint(agstrKensu) %>ページ）
									</FONT>
								</TD>
							</TR>
						</TABLE>	
					</TD>
					<TD width="25%" align="left">
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width="75px" 
						onclick="frmMeisai.hidKensakuHoukou.value=1;ajDisable(true);afChkMaisai();">
					</TD>
				</TR>
			</TABLE>			
	<%	end select %>

			<TD width="20%">
			</TD>
		</TR>
	</TABLE>

	<div id="Layer_Top" style="position:absolute; width:1015px; z-index:2;top: 45px; left: 0px;">
	<!--見出し・明細部-->
	<TABLE  ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
		   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
		   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
		   WIDTH="998px">

		<TR>
			<TD noWrap width="10%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">食材ｺｰﾄﾞ</FONT>
			</TD>
			<TD noWrap width="28%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
				<FONT color="white">食材名称</FONT>
			</TD>
			<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">新単価<br>開始日</FONT>
			</TD>
			<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">本部単価</FONT>
			</TD>
			<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">本部変更後<br>単価</FONT>
			</TD>
			<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">店舗単価</FONT>
			</TD>
			<td nowrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">単価適用区分</font>
				<br>
			<%	If agintTankaTekiyouKbn = 0 Then %>
					<font color="white">(UP率(%))</font>
			<%	ElseIf agintTankaTekiyouKbn = 1 Then %>
					<font color="white">(UP金額)</font>
			<%	Else %>
					<font color="white">(固定金額)</font>
			<%	End If %>
			</td>
			<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">店舗変更後<br>単価</FONT>
			</TD>
		<% if afChkKubunOne() Then %>
			<TD noWrap width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">店舗毎単価</FONT>
			</TD>
		<% end if %>
			<TD noWrap width="14%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">企業名</FONT>
			</TD>
		</TR>
		<TR>
			<TD noWrap width="18%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">規格</FONT>
			</TD>
			<TD noWrap width="10%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">相場品区分</FONT>
			</TD>
			<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">本部新単価</FONT>
			</TD>
			<TD noWrap width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<FONT color="white">店舗新単価</FONT>
			</TD>
		</TR>
		
	</TABLE>
	</div>
	<div id="Layer_Bottom" style="position:absolute; width:1015px; height:75%; overflow: auto;z-index:1; top: 85px; left: 0px;">
	<TABLE ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
	   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
	   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
	   WIDTH="998px">

	<%	apintI = 0
		Do until apintI > ubound(agvalTblData,2)
			' 本部旧単価を設定
			apOldHonbuTanka=cfSetZero(agvalTblData(4,apintI))
			' 店舗旧単価を設定
			apOldTenpoTanka=cfSetZero(agvalTblData(6,apintI))
			' 店舗旧単価適用区分を設定
			apOldTankaTekiyouKbn=CLng(agvalTblData(13,apintI))
			' 本部新単価を設定
			apNewHonbuTanka=cfSetZero(agvalTblData(5,apintI))
			' 店舗新単価を設定
			apNewTenpoTanka=cfSetZero(agvalTblData(7,apintI))
			' 店舗新単価適用区分を設定
			apNewTankaTekiyouKbn=CLng(agvalTblData(14,apintI))
		
			'単価アンマッチ時のbgcolor変更 Ver 002 by 田中
			if agvalTblData(9,apintI) = "UNMATCH" then
				apstrColor = MASTER_TABLE_SUBFIELD
			else
				apstrColor = MASTER_TABLE_FIELD
			end if
			
			select case cint(agvalTblData(11,apintI))
			case 1
				xTemp="相場品(通常)"
			case 2
				xTemp="相場品"
			case else
				xTemp=""
			end select
			if ubound(agvalTblData,2)=0 then
				xIndex=""
			else
				xIndex="[" & apintI & "]"
			end if
		%>
		<TR height="10px" bgcolor="<% = apstrColor %>">
			<!--業者食材コード-->
			<TD noWrap width="10%" height="10px" rowspan="2" align="right"><% = agvalTblData(0,apintI) %>
				<INPUT type="hidden" name="hidKSyokuzai" value="<%= agvalTblData(0,apintI) %>">
			</TD>
			<!--業者食材名称-->
			<TD style="word-break: break-all" width="28%" height="10px" colspan="2" ><% = rtrim(agvalTblData(1,apintI)) %>
			</TD>
			<!--業者新単価開始日-->
			<TD noWrap width="8%" height="10px" rowspan="2">
		<%	if agvalTblData(3,apintI) = "9999/99/99" then	%>
				<LABEL>&nbsp;</LABEL>
			</td>
		<%	else	%>
				<LABEL><% = agvalTblData(3,apintI) %></LABEL>
			</TD>
		<%	end if	%>
			<!--業者本部単価-->
			<TD noWrap width="8%" height="10px" align="right"><% = Formatnumber(apOldHonbuTanka,2,-1,0,0) %>
			</TD>
			<!--業者本部変更後単価-->
			<TD nowrap width="8%" height="10px" rowspan=2>
				<input name="txtHonbuTanKa" maxlength="10" value="" style="width: 100%;height: 20px;text-align:right" 
				onchange="if (((document.frmMeisai.txtTenpoTanKa<%=xIndex%>.value==0||document.frmMeisai.txtTenpoTanKa<%=xIndex%>.value=='')==true) && <%=agintTankaTekiyouKbn%> == 2)
				{document.frmMeisai.txtTenpoTanKa<%=xIndex%>.value=this.value;}" onfocus="this.focus();">
			</TD>
			<!--業者店舗単価-->
			<TD noWrap width="8%" height="10px" align="right">
				<% = Formatnumber(afCalcTenpoTanka(apOldHonbuTanka,apOldTenpoTanka,apOldTankaTekiyouKbn),2,-1,0,0) %>
			</TD>
			<!-- 単価適用区分 -->
			<td nowrap width="8%" height="10px" align="center">
			<%	Call asTankaTekiyouKbnHTML(apOldTankaTekiyouKbn) %>
			</td>
			<!--業者店舗変更後単価-->
			<TD nowrap  rowspan=2 width="8%">
				<input name="txtTenpoTanKa" maxlength="10" value="" style="width: 100%;height: 20px;text-align:right" onfocus="this.focus();">
			</TD>
			<% if agintTenpoFlg = 1 Then %>
				<!-- 店舗毎単価 -->
				<td nowrap width="8%" height="10px" align="center">
				<% if agvalTblData(16,apintI) <> "" Then%>
					<!--設定ボタン表示-->
					<INPUT type="button" value="設定" name=btnSettei style="WIDTH: 75px" width="75px" 
							onclick="afOpenTenpoSubWin(
								agvalTblData(0,apintI).value
								,agvalTblData(1,apintI).value
								,agvalTblData(2,apintI).value
								,agvalTblData(11,apintI).value
								,agstrFromDate.value
							);" disabled>
				<% end if %>
				</td>
			<% end if %>
			<!--企業略称-->
			<TD style="word-break: break-all" rowspan=2 width="14%"><% = cfSetSpace(agvalTblData(10,apintI)) %>
			</TD>
		</TR>
		<TR height="10px" bgcolor="<% = apstrColor %>">
			<!--規格-->
			<TD style="word-break: break-all" width="18%" height="10px"><% = cfSetSpace(agvalTblData(2,apintI)) %>
			</TD>
			<!--相場品-->
			<TD noWrap width="10%" height="10px" align="center"><% = cfSetSpace(xTemp) %>
				<input type="hidden" name="hidSoubaKbn" value="<%=agvalTblData(11,apintI)%>">
			</TD>
			<!--業者本部新単価-->
			<TD noWrap width="8%" height="10px" align="right"><% = Formatnumber(apNewHonbuTanka,2,-1,0,0) %>
				<INPUT type="hidden" name="hidHonbuTanKa" value="<%= Formatnumber(apNewHonbuTanka,2,-1,0,0) %>">
			</TD>
			<!--業者店舗新単価-->
			<TD noWrap width="8%" height="10px" align="right">
				<% = Formatnumber(afCalcTenpoTanka(apNewHonbuTanka,apNewTenpoTanka,apNewTankaTekiyouKbn),2,-1,0,0) %>
			</TD>
				<INPUT type="hidden" name="hidTenpoTanKa" value="<%= Formatnumber(apNewTenpoTanka,2,-1,0,0) %>">
			<td nowrap width="80px" height="10px" align="center">
			<%	Call asTankaTekiyouKbnHTML(apNewTankaTekiyouKbn) %>
			</td>
			<INPUT type="hidden" name="hidKigyoCd" value="<%= agvalTblData(8,apintI) %>">
			<INPUT type="hidden" name="hidSID" value="<%= agvalTblData(12,apintI) %>">
<!-- add-sta 2005/09/14 by 安倍 仕様変更対応 -->
			<INPUT type="hidden" name="hidUserID" value="<%= agvalTblData(15,apintI) %>">
<!-- add-end 2005/09/14 by 安倍 仕様変更対応 -->
			<INPUT type="hidden" name="hidUpData1"value="0">	
			<INPUT type="hidden" name="hidUpData2"value="0">
		</TR>

	<%		apintI = apintI + 1
		Loop
		agintDispCnt = apintI
	%>
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">
		<INPUT type="hidden" name="hidMeisaiCnt" value="<%= ubound(agvalTblData,2) %>">
		<input type="hidden" name="hidFromNen" value="<%= Request("hidFromNen") %>">
		<input type="hidden" name="hidFromTuki" value="<%= Request("hidFromTuki") %>">
		<input type="hidden" name="hidFromHi" value="<%= Request("hidFromHi") %>">
		<input type="hidden" name="hidKigyo" value="<%= Request("hidKigyo") %>">
		<input type="hidden" name="hidKensu" value="<%= Request("hidKensu") %>">
		<input type="hidden" name="hidDispCnt" value="<%= agintDispCnt %>">
		<INPUT type="hidden" name="hidKousin" value="0">
		<INPUT type="hidden" name="hidmode" value="0">
		<input type="hidden" name="hidToNen" value="<%=DatePart("yyyy",now)%>">
		<input type="hidden" name="hidToTuki" value="<%=right("00" & DatePart("m",now),2)%>">
		<input type="hidden" name="hidToHi" value="<%=right("00" & DatePart("d",now),2)%>">
		<input type="hidden" name="hidSyokuzaiCodeFrom" value="<%=agstrSyokuzaiCodeFrom%>">
		<input type="hidden" name="hidSyokuzaiCodeTo" value="<%=agstrSyokuzaiCodeTo%>">
		<input type="hidden" name="hidSyokuzaiName" value="<%=agstrSyokuzaiName%>">
		<input type="hidden" name="hidTankaTekiyouKbn" value="<%=agintTankaTekiyouKbn%>">
	</TABLE>
	</div>
	</form>

	<!--店舗毎単価設定 POPUP用フォーム-->
	<form action="pop.asp" method="post" name="frmTenpoSubWin" onsubmit="return false">
		<input type="hidden" name="hidSyokuzaiId">
		<input type="hidden" name="hidSyokuzaiName">
		<input type="hidden" name="hidKikaku">
		<input type="hidden" name="hidSoubahin">
		<input type="hidden" name="hidTankaFromDate">
	</form>

	</CENTER>
	</BODY>
</HTML>
	

<%
end sub
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong>データベースエラー<br>管理者にお問い合わせください
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
%>
<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong>検索データはありませんでした
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong>ユーザによりデータが削除されています。<BR>
						検索をやり直してください。
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub

function asUpData()
'************************************************************************
'*  関数名　　: sub asUpData() 
'*  機能概要　: 業者新単価の更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/26 Ver 001 版数を001とする  by 白石
'*  　　　　　: 2001/04/19 Ver 002 更新文をSQLに変更  by 林田
'*  　　　　　: 2005/08/10 Rev5.8.10 検索条件追加対応 by 安倍
'*            : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'*            : Rev 19.3.28  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim Idx
	Dim apstrTemp	'業者新単価開始日格納用
	Dim apstrMsg	'ﾒｯｾｰｼﾞ
	Dim apintindex
	Dim apintAutoApproveKubun   '自動承認区分
	Dim apintShoninKubun        '承認区分
	Dim apblnSoubahinFlg        '相場品ﾌﾗｸﾞ
	Dim apblnShoninTsuchiFlg    '相場品の売価変更通知ﾌﾗｸﾞ
'	on Error Resume next
	
	asUpData = false

'************* 変更 -S- Hayashida **************

	'データベース接続
	call cfConnectDatabase
	
	'▼▼トランザクションの開始▼▼
    objConn.begintrans

	for Idx=1 to cInt(agintDispCnt)
		apintindex = Idx-1
		
		if	(Request("hidUpData1")(Idx) = 1) or (Request("hidUpData2")(Idx) = 1) then
			xStr ="select 業者新単価開始日 from M_業者企業食材" 
			xStr = xStr & " where 食材ID = " & Request("hidSID")(Idx)
			'xStr = xStr & " AND 業者CD = " & Session("wk_ComCD")
			'xStr = xStr & " AND 業者食材CD = '" & Request("hidKSyokuzai")(Idx) & "'"
			'xStr = xStr & " AND 企業CD = " & Request("hidKigyoCd")(Idx)

			agintResultFlg = cfGetSearchData(xStr,apstrTemp,false)

'			if objRS.EOF then
			if agintResultFlg = SQL_DATA_NONE then
				'データがすでに削除されている時の処理
%>
				<body onload="CommandRedrawNone();">
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
					<tr align="center">
						<td NOWRAP align="center">
						<center><font color="red" size="4"><strong>業者コード「<% = Session("wk_ComCD") %>」・業者食材コード「<% = Request("hidKSyokuzai")(Idx) %>」・<br>
							企業コード「<% = Request("hidKigyoCd")(Idx) %>」は、他のユーザにより<br>
							データが削除されています</strong></font></center></td></tr>
					</table>
				</body>
				</html>
<%				call cfCloseDatabase
				exit function
			else
				
				'ﾃﾞｰﾀがあったときのみ更新
				if agintResultFlg = SQL_SUCCESS then
				    
				    '自動承認区分の取得
	                If Not afGetAutoApproveKubun(Request("hidKigyoCd")(Idx),apintAutoApproveKubun) Then
	                    agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
	                End If
	                
	                '食材の承認区分の取得
	                If Not afGetShokuzaiShoninKubun(Request("hidSID")(Idx),apintShoninKubun) Then
	                    agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
	                End If
	                
	                '自動承認ﾌﾗｸﾞの設定
	                apblnAutoApproveFlg = False
	                Select Case apintAutoApproveKubun
	                Case P_CON_AUTOAPPROVE_KUBUN_BOTH
	                    apblnAutoApproveFlg = True
	                Case P_CON_AUTOAPPROVE_KUBUN_SHINKI_ONLY
	                    If apintShoninKubun = P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	                        apblnAutoApproveFlg = True
	                    End If
	                Case P_CON_AUTOAPPROVE_KUBUN_KOUSHIN_ONLY
	                    If apintShoninKubun > P_CON_SHONIN_KUBUN_UNAPPROVED_SHINKI Then
	                        apblnAutoApproveFlg = True
	                    End If
	                End Select
	                
	                '対象の食材が相場品かどうかの取得
	                If Not afGetShokuzaiSoubahinKubun(Request("hidSID")(Idx), apintShoninKubun, apblnSoubahinFlg) Then
	                    agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
	                End If
	                
	                If apblnSoubahinFlg Then
	                    '食材登録ルールの相場品の売価変更通知設定の取得
	                    If Not afGetRegistRule_HenkouTsuchi(Request("hidKigyoCd")(Idx),apblnShoninTsuchiFlg) Then
	                        agintMode = 99
						    objConn.rollbacktrans	'ロールバック
						    exit for
	                    End If
	                Else
	                    apblnShoninTsuchiFlg = True
	                End If 
	                
	                
	                
					'データ更新
					xStr = " UPDATE M_業者企業食材 SET" 
					xStr = xStr & " M_業者企業食材.業者新単価開始日='" & agstrFromDate & "'"		'新単価開始日
'' upd-sta 2005/09/14 by 安倍 仕様変更対応
					' 登録ﾕｰｻﾞIDが未設定ならば
					If Request("hidUserID")(Idx) = "" Or IsNull(Request("hidUserID")(Idx)) Then
						xStr = xStr & ",M_業者企業食材.登録ﾕｰｻﾞID='" & Session("LogonID") & "'"		'登録ユーザーＩＤ
						xStr = xStr & ",M_業者企業食材.登録日付='" & agstrSysDate & "'"			'登録日付					
					Else
						xStr = xStr & ",M_業者企業食材.修正ﾕｰｻﾞID='" & Session("LogonID") & "'"		'修正ユーザーＩＤ
						xStr = xStr & ",M_業者企業食材.修正日付='" & agstrSysDate & "'"			'修正日付					
					End If
''					xStr = xStr & ",M_業者企業食材.修正ﾕｰｻﾞID='" & Session("LogonID") & "'"		'修正ユーザーＩＤ
''					xStr = xStr & ",M_業者企業食材.修正日付='" & agstrSysDate & "'"			'修正日付					
'' upd-end 2005/09/14 by 安倍 仕様変更対応
					if Request("hidUpData1")(Idx) = 1	then
						xStr = xStr & ",M_業者企業食材.業者本部新売価 =" & Formatnumber(Request("txtHonbuTanKa")(Idx),2,-1,0,0)	'本部新売価
					end if
					
					if Request("hidUpData2")(Idx) = 1	then
						xStr = xStr & ",M_業者企業食材.業者店舗新売価 =" & Formatnumber(Request("txtTenpoTanKa")(Idx),2,-1,0,0)	'店舗新売価
					end if
					
					if apstrTemp <= left(agstrSysDate,10) then
						xStr = xStr & ",M_業者企業食材.業者前回新単価開始日=M_業者企業食材.業者新単価開始日"
						xStr = xStr & ", M_業者企業食材.業者店舗旧単価適用区分 = M_業者企業食材.業者店舗新単価適用区分 "
						xStr = xStr & ", M_業者企業食材.業者店舗新単価適用区分 = " & agintTankaTekiyouKbn
						if Request("hidUpData1")(Idx) = 1	then
							xStr = xStr & ",M_業者企業食材.業者本部旧売価 = M_業者企業食材.業者本部新売価"
							xStr = xStr & ",M_業者企業食材.業者前回本部旧売価 = M_業者企業食材.業者本部旧売価"
							xStr = xStr & ",M_業者企業食材.業者前回本部新売価 = M_業者企業食材.業者本部新売価"
						end if
						if Request("hidUpData2")(Idx) = 1	then
							xStr = xStr & ",M_業者企業食材.業者店舗旧売価 = M_業者企業食材.業者店舗新売価" 	 		'店舗旧売価
							xStr = xStr & ", M_業者企業食材.業者前回店舗新売価 = CASE WHEN M_業者企業食材.業者店舗新単価適用区分 = 0 THEN "
							xStr = xStr & "		M_業者企業食材.業者本部新売価 + (M_業者企業食材.業者本部新売価 * (M_業者企業食材.業者店舗新売価 / 100)) "
							xStr = xStr & " WHEN M_業者企業食材.業者店舗新単価適用区分 = 1 THEN "
							xStr = xStr & "		M_業者企業食材.業者本部新売価 + M_業者企業食材.業者店舗新売価 "
							xStr = xStr & " WHEN M_業者企業食材.業者店舗新単価適用区分 <> 0 OR M_業者企業食材.業者店舗新単価適用区分 <> 1 THEN "
							xStr = xStr & "		M_業者企業食材.業者店舗新売価 END "
							xStr = xStr & ", M_業者企業食材.業者前回店舗旧売価 = CASE WHEN M_業者企業食材.業者店舗旧単価適用区分 = 0 THEN "
							xStr = xStr & "		M_業者企業食材.業者本部旧売価 + (M_業者企業食材.業者本部旧売価 * (M_業者企業食材.業者店舗旧売価 / 100)) "
							xStr = xStr & " WHEN M_業者企業食材.業者店舗旧単価適用区分 = 1 THEN "
							xStr = xStr & "		M_業者企業食材.業者本部旧売価 + M_業者企業食材.業者店舗旧売価 "
							xStr = xStr & " WHEN M_業者企業食材.業者店舗旧単価適用区分 <> 0 OR M_業者企業食材.業者店舗旧単価適用区分 <> 1 THEN "
							xStr = xStr & "		M_業者企業食材.業者店舗旧売価 END "
						end if
					end if
					If apblnAutoApproveFlg Then
					    '--*自動承認の場合
					    xStr = xStr & ",M_業者企業食材.企業反映日付 = '" & agstrSysDate & "'"
					Else
					    If apblnShoninTsuchiFlg = False Then
					        '--*食材登録ルール.相場品の売価変更承認通知が「通知なし」の場合のみ
					        '---相場品食材で、使用中＆承認済みの場合は自動承認
					        xStr = xStr & ",M_業者企業食材.企業反映日付 = CASE WHEN VM_企業食材一覧.使用区分 = 1 "
					        xStr = xStr & " AND ((IsNull(M_業者企業食材.修正日付,'') = '' AND M_業者企業食材.企業反映日付 >= IsNull(M_業者企業食材.登録日付,'')) OR (IsNull(M_業者企業食材.修正日付,'') <> '' AND M_業者企業食材.企業反映日付 >= M_業者企業食材.修正日付)) "
					        xStr = xStr & " AND (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN '" & agstrSysDate & "' ELSE M_業者企業食材.企業反映日付 END "
					    End If
					End If
                    xStr = xStr & " ,最終更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
                    xStr = xStr & " ,最終更新日付 = '" & agstrSysDate & "' "
                    xStr = xStr & " ,最終更新利用者区分 = '" & SESSION("ComType") & "' "
                    xStr = xStr & " ,最終更新ｽﾃｰﾀｽ = 10 "
					
					xStr = xStr & " FROM M_業者企業食材 left join VM_企業食材一覧 on "
					xStr = xStr & " M_業者企業食材.食材ID = VM_企業食材一覧.食材ID "
					xStr = xStr & " where M_業者企業食材.食材ID = " & Request("hidSID")(Idx)

					objConn.execute xStr,aglngRecCnt

					If ERR.NUMBER = 0 Then
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(1,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					Else
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
					End If
					
					If apblnAutoApproveFlg Then
					    '--*自動承認の場合
					    '---業者売価を企業売価に反映
					    xStr = " UPDATE M_業者企業食材 SET" 
					    xStr = xStr & " M_業者企業食材.本部新売価 = M_業者企業食材.業者本部新売価"
					    xStr = xStr & ",M_業者企業食材.店舗新売価 = M_業者企業食材.業者店舗新売価"
					    xStr = xStr & ",M_業者企業食材.本部旧売価 = M_業者企業食材.業者本部旧売価"
					    xStr = xStr & ",M_業者企業食材.店舗旧売価 = M_業者企業食材.業者店舗旧売価"
					    xStr = xStr & ",M_業者企業食材.新単価開始日 = M_業者企業食材.業者新単価開始日"
					    xStr = xStr & ",M_業者企業食材.前回新単価開始日 = M_業者企業食材.業者前回新単価開始日"
					    xStr = xStr & ",M_業者企業食材.前回本部旧売価 = M_業者企業食材.業者前回本部旧売価"
					    xStr = xStr & ",M_業者企業食材.前回本部新売価 = M_業者企業食材.業者前回本部新売価"
					    xStr = xStr & ",M_業者企業食材.前回店舗旧売価 = M_業者企業食材.業者前回店舗旧売価"
					    xStr = xStr & ",M_業者企業食材.前回店舗新売価 = M_業者企業食材.業者前回店舗新売価"
					    xStr = xStr & ",M_業者企業食材.店舗旧単価適用区分 = M_業者企業食材.業者店舗旧単価適用区分"
					    xStr = xStr & ",M_業者企業食材.店舗新単価適用区分 = M_業者企業食材.業者店舗新単価適用区分"
					    xStr = xStr & " FROM M_業者企業食材"
					    xStr = xStr & " where M_業者企業食材.食材ID = " & Request("hidSID")(Idx)
					Else
					    xStr = " UPDATE M_業者企業食材 SET" 
					    If apblnShoninTsuchiFlg = False Then
					    '--*食材登録ルール.相場品の売価変更承認通知が「通知なし」の場合
					    '---未使用食材、もしくは相場品食材に関しては業者売価を企業売価に反映
					        xStr = xStr & " M_業者企業食材.本部新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN  M_業者企業食材.業者本部新売価 ELSE M_業者企業食材.本部新売価 END "
					        xStr = xStr & ",M_業者企業食材.店舗新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者店舗新売価 ELSE M_業者企業食材.店舗新売価 END "
					        xStr = xStr & ",M_業者企業食材.本部旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN  M_業者企業食材.業者本部旧売価 ELSE M_業者企業食材.本部旧売価 END "
					        xStr = xStr & ",M_業者企業食材.店舗旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN  M_業者企業食材.業者店舗旧売価 ELSE M_業者企業食材.店舗旧売価 END "
					        xStr = xStr & ",M_業者企業食材.新単価開始日 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者新単価開始日 ELSE M_業者企業食材.新単価開始日 END "
					        xStr = xStr & ",M_業者企業食材.前回新単価開始日 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者前回新単価開始日 ELSE M_業者企業食材.前回新単価開始日 END "
					        xStr = xStr & ",M_業者企業食材.前回本部旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者前回本部旧売価 ELSE M_業者企業食材.前回本部旧売価 END "		
					        xStr = xStr & ",M_業者企業食材.前回本部新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者前回本部新売価 ELSE M_業者企業食材.前回本部新売価 END "	 	 		
					        xStr = xStr & ",M_業者企業食材.前回店舗旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者前回店舗旧売価 ELSE M_業者企業食材.前回店舗旧売価 END "	
					        xStr = xStr & ",M_業者企業食材.前回店舗新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者前回店舗新売価 ELSE M_業者企業食材.前回店舗新売価 END "	
					        xStr = xStr & ",M_業者企業食材.店舗旧単価適用区分 = CASE WHEN "
					        xStr = xStr & "	VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者店舗旧単価適用区分 ELSE M_業者企業食材.店舗旧単価適用区分 END "
					        xStr = xStr & ",M_業者企業食材.店舗新単価適用区分 = CASE WHEN "
					        xStr = xStr & "	VM_企業食材一覧.使用区分 = 0 OR (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
					        xStr = xStr & " THEN M_業者企業食材.業者店舗新単価適用区分 ELSE M_業者企業食材.店舗新単価適用区分 END "
					    Else
					    '--*食材登録ルール.相場品の売価変更承認通知が「通知あり」の場合
					    '---未使用食材に関しては業者売価を企業売価に反映
					        xStr = xStr & " M_業者企業食材.本部新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN  M_業者企業食材.業者本部新売価 ELSE M_業者企業食材.本部新売価 END "
					        xStr = xStr & ",M_業者企業食材.店舗新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者店舗新売価 ELSE M_業者企業食材.店舗新売価 END "
					        xStr = xStr & ",M_業者企業食材.本部旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN  M_業者企業食材.業者本部旧売価 ELSE M_業者企業食材.本部旧売価 END "
					        xStr = xStr & ",M_業者企業食材.店舗旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN  M_業者企業食材.業者店舗旧売価 ELSE M_業者企業食材.店舗旧売価 END "
					        xStr = xStr & ",M_業者企業食材.新単価開始日 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者新単価開始日 ELSE M_業者企業食材.新単価開始日 END "
					        xStr = xStr & ",M_業者企業食材.前回新単価開始日 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者前回新単価開始日 ELSE M_業者企業食材.前回新単価開始日 END "
					        xStr = xStr & ",M_業者企業食材.前回本部旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者前回本部旧売価 ELSE M_業者企業食材.前回本部旧売価 END "		
					        xStr = xStr & ",M_業者企業食材.前回本部新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者前回本部新売価 ELSE M_業者企業食材.前回本部新売価 END "	 	 		
					        xStr = xStr & ",M_業者企業食材.前回店舗旧売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者前回店舗旧売価 ELSE M_業者企業食材.前回店舗旧売価 END "	
					        xStr = xStr & ",M_業者企業食材.前回店舗新売価 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者前回店舗新売価 ELSE M_業者企業食材.前回店舗新売価 END "	
					        xStr = xStr & ",M_業者企業食材.店舗旧単価適用区分 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者店舗旧単価適用区分 ELSE M_業者企業食材.店舗旧単価適用区分 END "
					        xStr = xStr & ",M_業者企業食材.店舗新単価適用区分 = CASE WHEN VM_企業食材一覧.使用区分 = 0 "
					        xStr = xStr & " THEN M_業者企業食材.業者店舗新単価適用区分 ELSE M_業者企業食材.店舗新単価適用区分 END "
					    End If
					    xStr = xStr & " FROM M_業者企業食材 left join VM_企業食材一覧 on "
					    xStr = xStr & " M_業者企業食材.食材ID = VM_企業食材一覧.食材ID "
					    xStr = xStr & " where M_業者企業食材.食材ID = " & Request("hidSID")(Idx)
					End If

					objConn.execute xStr,aglngRecCnt

					If ERR.NUMBER = 0 Then
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(1,xStr,aglngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						
						'◆M_業者企業食材_承認履歴の登録、更新（ストアド）
                        If Not(afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(apblnShoninTsuchiFlg, Request("hidSID")(Idx))) Then
			                agintMode = 99
						    objConn.rollbacktrans	'ロールバック
						    exit for
		                End If
					Else
						'ｴﾗｰﾛｸﾞ
						Call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						agintMode = 99
						objConn.rollbacktrans	'ロールバック
						exit for
					End If

					'************* 変更 -E- Hayashida **************

				end if
			end if
		end if

	next
    
    if agintMode <> 99 then
        objConn.committrans
        '▲▲トランザクションの終了▲▲
    End If
    
	call cfCloseDatabase
	asUpData = true
	
	apstrMsg = ""
	if agintMode = 99 then
		apstrMsg="更新に失敗しました"	
	else
		apstrMsg="更新が終了しました"	
	end if
	
	if (apstrMsg<>"") and (agintMode<>0) then 	
%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4"><strong><%=apstrMsg%></strong></font></center></td></tr>
			</table>
		</body>
		</html>
<%	end if
end function

%>
<%
Function afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(ByVal vblnShoninTsuchiFlg, ByVal vlngShokuzaiId)
'************************************************************************
'*  関数名      : Function afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update
'*  機能概要    : ストアドプロシージャ「PM_業者企業食材_承認履歴_登録更新」の実行
'*  引数        : ByVal vblnShoninTsuchiFlg : 承認通知ﾌﾗｸﾞ(IN)
'*              : ByVal vlngShokuzaiId : 食材ID(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
Dim xintActionType  '(1:業者の登録・更新(自動承認なし) 2:業者の登録・更新(自動承認) 3:業者の確認処理)
Dim xCommand
Dim xErrorCd
	
	
	afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update = False
	
	If apblnAutoApproveFlg = True Then
	    xintActionType = 2
	Else
	    xintActionType = cfIIF(vblnShoninTsuchiFlg,1,2)
	End If
	
	Set xCommand = Server.CreateObject ("ADODB.Command")
	
	With xCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定
		.CommandText = "PM_業者企業食材_承認履歴_登録更新"
		
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("R_value", 3, 4)									'実行結果
		.Parameters.Append .CreateParameter("intActionType", 3, 1, 4, xintActionType)			'処理タイプ
		.Parameters.Append .CreateParameter("numShokuzaiId", 3, 1, 12, vlngShokuzaiId)			'食材ID
		.Parameters.Append .CreateParameter("varProgramId", 200, 1, 8, SESSION("PROCID"))		'プログラムID
		.Parameters.Append .CreateParameter("varUserId", 200, 1, 8, Session("LogonID"))			'ユーザID
		.Parameters.Append .CreateParameter("varUpdateDate", 200, 1, 19, agstrSysDate)	    '更新日時
		Call csOutputLogTxt(0, "afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(meisai.asp):【PM_業者企業食材_承認履歴_登録更新】intActionType=" & xintActionType & ",numShokuzaiId=" & vlngShokuzaiId, "Debug", SESSION("PROCID"))
		
		'実行
		.Execute
		
		'ｴﾗｰｺｰﾄﾞｾｯﾄ
		If .Parameters("R_Value").Value = "" Then
			xErrorCd = 99
		Else
			xErrorCd = .Parameters("R_Value").Value
		End If
		If xErrorCd <> 0 Then
			apstrMessage = MSG_ERR001
			Call csOutputLogTxt(Err.Number, "afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update(meisai.asp):" & xErrorCd & ":" & Err.Description, "Error", SESSION("PROCID"))
			Set xCommand = Nothing
			Exit Function
		End If
		
	End With
	
	Set xCommand = Nothing
	
	afExecute_PMGyoshaKigyoShokuzai_ShoninHistory_Update = True
	
End Function
%>
<%
Function afGetAutoApproveKubun(ByVal vlngKigyoCd, ByRef rintAutoApproveKubun)
'************************************************************************
'*  関数名      : Function afGetAutoApproveKubun
'*  機能概要    : M_企業仕入先の自動承認区分の取得
'*  引数        : ByVal vlngKigyoCd          : 企業CD
'*              : ByRef rintAutoApproveKubun : 自動承認区分
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        : 
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetAutoApproveKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [食材自動承認区分]"
	xSql = xSql & " FROM [M_企業仕入先]"
	xSql = xSql & " WHERE [企業CD] = ?"
	xSql = xSql & " AND [仕入先CD] = ?"
	Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'仕入先CD:Numeric(8, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, rintAutoApproveKubun, "afGetAutoApproveKubun(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
	    Set xParameterList = Nothing
	    Exit Function
	Case SQL_DATA_NONE
	    rintAutoApproveKubun = P_CON_AUTOAPPROVE_KUBUN_NONE
	Case SQL_SUCCESS
	    rintAutoApproveKubun = cfTryCInt(rintAutoApproveKubun,0)
	End Select 
	
	afGetAutoApproveKubun = True
	
	Set xParameterList = Nothing
    
End Function
%>
<%
Function afGetShokuzaiShoninKubun(ByVal vlngShokuzaiId, ByRef rintShoninKubun)
'************************************************************************
'*  関数名      : Function afGetShokuzaiShoninKubun
'*  機能概要    : 食材の承認区分の取得
'*  引数        : ByVal vlngShokuzaiId  : 食材ID
'*              : ByRef rintShoninKubun : 承認区分
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetShokuzaiShoninKubun = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN 承認履歴.[ステータス] IS NULL "
	xSql = xSql & "   THEN ( CASE WHEN [M_業者企業食材].[企業反映日付] IS NULL "
    xSql = xSql & "			THEN 0 "
    xSql = xSql & "	        WHEN [M_業者企業食材].[企業反映日付] < ISNULL([M_業者企業食材].[修正日付],[M_業者企業食材].[登録日付]) "
    xSql = xSql & "			THEN 1 "
    xSql = xSql & "			ELSE 2 "
    xSql = xSql & "			END) "
	xSql = xSql & "	ELSE 承認履歴.[ステータス] "
    xSql = xSql & "	END AS 承認区分 "
    xSql = xSql & " FROM [M_業者企業食材] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN ("
	xSql = xSql & " SELECT * FROM M_業者企業食材_承認履歴 "
    xSql = xSql & " WHERE NOT EXISTS ( "
    xSql = xSql & " 	SELECT * FROM M_業者企業食材_承認履歴 TMP "
    xSql = xSql & " 	WHERE TMP.食材ID = M_業者企業食材_承認履歴.食材ID "
    xSql = xSql & " 	AND TMP.更新日時 > M_業者企業食材_承認履歴.更新日時  "
    xSql = xSql & " ) "
	xSql = xSql & " ) AS 承認履歴"
	xSql = xSql & " ON 承認履歴.[食材ID] = [M_業者企業食材].[食材ID]"
	
	xSql = xSql & " WHERE [M_業者企業食材].[食材ID] = ?"
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetShokuzaiShoninKubun(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		Exit Function
	Case Else
	    rintShoninKubun = CInt(xTemp) 
	End Select
	
	Set xParameterList = Nothing
	
	afGetShokuzaiShoninKubun = True
	
End Function
%>
<%
Function afGetShokuzaiSoubahinKubun(ByVal vlngShokuzaiId, ByVal vintShoninKubun, ByRef rblnSoubahinFlg)
'************************************************************************
'*  関数名      : Function afGetShokuzaiSoubahinKubun
'*  機能概要    : 対象の食材が相場品かどうかの取得
'*  引数        : ByVal vlngShokuzaiId  : 食材ID
'*              : ByVal vintShoninKubun : 承認区分
'*              : ByRef rblnSoubahinFlg : 相場品ﾌﾗｸﾞ
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTemp
	
	afGetShokuzaiSoubahinKubun = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " CASE WHEN VM_企業食材一覧.使用区分 = 1"
	xSql = xSql & " AND (M_業者企業食材.相場品区分 = M_業者企業食材.業者相場品区分 AND M_業者企業食材.相場品区分 = 2) "
	xSql = xSql & " THEN 1 "
	xSql = xSql & " ELSE 0 END AS 相場品ﾌﾗｸﾞ "
	xSql = xSql & " FROM M_業者企業食材 "
	xSql = xSql & " LEFT JOIN VM_企業食材一覧 "
	xSql = xSql & " ON M_業者企業食材.食材ID = VM_企業食材一覧.食材ID "
	xSql = xSql & " WHERE M_業者企業食材.食材ID = ? "
	Call xParameterList.AddNumeric(vlngShokuzaiId, 12, 0)			'食材ID:Numeric(12, 0)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetShokuzaiSoubahinKubun(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
	    Set xParameterList = Nothing
		Exit Function
	Case Else
	    If vintShoninKubun = P_CON_SHONIN_KUBUN_APPROVED Then
	        rblnSoubahinFlg = (CInt(xTemp) = 1) 
	    Else
	        rblnSoubahinFlg = False
	    End If
	End Select
	
	Set xParameterList = Nothing
	
	afGetShokuzaiSoubahinKubun = True
	

End Function
%>
<%
Function afGetRegistRule_HenkouTsuchi(ByVal vlngKigyoCd, ByRef rblnShoninTsuchiFlg)
'************************************************************************
'*  関数名      : Function afGetRegistRule
'*  機能概要    : 食材登録ルールマスタデータの取得処理
'*  引数        : ByVal vlngKigyoCd : 企業CD(IN)
'*              : ByRef rblnShoninTsuchiFlg：相場品の売価変更通知 (OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.25  M_業者企業食材_承認履歴更新処理追加 by 森川
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetRegistRule_HenkouTsuchi = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " [相場品の売価変更承認通知]"
	xSql = xSql & " FROM [M_食材登録ﾙｰﾙ] WITH(NOLOCK)"
	
	xSql = xSql & " WHERE [M_食材登録ﾙｰﾙ].[仕入先CD] in (0, ?) "
	    Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)		'仕入先CD:Numeric(8, 0)
	xSql = xSql & " AND [M_食材登録ﾙｰﾙ].[企業CD] = ? "
	    Call xParameterList.AddNumeric(vlngKigyoCd, 8, 0)		        '企業CD:Numeric(8, 0)
	xSql = xSql & " ORDER BY [仕入先CD] DESC"
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetRegistRule_HenkouTsuchi(meisai.asp)", SESSION("PROCID"), apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		rblnShoninTsuchiFlg = False
	Case Else
		'SQL_SUCCESS
		rblnShoninTsuchiFlg = (CInt(xTempTbl(0,0)) = 2)
	End Select
	
	Set xParameterList = Nothing
	
	afGetRegistRule_HenkouTsuchi = True
	
End Function
%>
<%
Sub asTankaTekiyouKbnHTML(apintKbn)
'************************************************************************
'*  関数名　　: Sub asTankaTekiyouKbnHTML(apintKbn)
'*  版数　　　: 001
'*  機能概要　: 新(旧)単価適用区分表示HTML分作成
'*  引数　　　: apintKbn: == 0 : UP率
'*            :         : == 1 : UP金額
'*            :         : == 2 : 固定金額
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/10 Rev5.8.10 版数を001とする by 安倍
'************************************************************************
	' 検索条件に設定されている適用区分と一致しないならば
	If CLng(agintTankaTekiyouKbn) <> apintKbn Then
		If apintKbn = 0 Then
%>			<font color=red>UP率(%)</font>
<%		ElseIf apintKbn = 1 Then %>
			<font color=red>UP金額</font>
<%		Else %>
			<font color=red>固定金額</font>
<%		End If 
	Else
%>		<font>&nbsp;</font>
<%	End If
End Sub %>

<%
Function afCalcTenpoTanka(apHonbuTanka,apTenpoTanka,apTankaTekiyouKbn)
'************************************************************************
'*  関数名　　: Function afCalcTenpoTanka(apHonbuTanka,apTenpoTanka,apTankaTekiyouKbn)
'*  版数　　　: 001
'*  機能概要　: 新(旧)店舗単価を単価適用区分から計算
'*  引数　　　: apHonbuTanka		: 新(旧)本部単価
'*            : apTenpoTanka		: 新(旧)店舗単価
'*            : apTankaTekiyouKbn	: 店舗単価適用区分
'*  戻り値　　: 単価適用区分から計算した店舗単価
'*  備考　　　:
'*  更新履歴　: 2005/08/10 Rev5.8.10 版数を001とする by 安倍
'************************************************************************
	afCalcTenpoTanka = 0.0

	Select Case apTankaTekiyouKbn
		Case 0		' UP率が選択されている場合
			' UP率に0(%)が設定されている場合
			If apTenpoTanka = 0 Then
				' 店舗単価に本部単価の値をそのまま設定
				afCalcTenpoTanka = apHonbuTanka
			Else
				' 本部単価に対して店舗単価に設定されている値を掛けた値が店舗単価となる
				afCalcTenpoTanka = apHonbuTanka + (apHonbuTanka * (apTenpoTanka/100))
			End If
		Case 1		' UP金額が選択されている場合
			' 本部単価に対して店舗単価に設定されている値を足した値が店舗単価となる
			afCalcTenpoTanka = apHonbuTanka + apTenpoTanka
		Case Else	' 固定金額が選択されている場合
			' 店舗単価は計算の必要なし
			afCalcTenpoTanka = apTenpoTanka
	End Select
		
End Function
%>
<%
Sub asCreateSelectPageHTML()
'************************************************************************
'*  関数名　　: Sub asCreateSelectPageHTML
'*  版数　　　: 001
'*  機能概要　: 表示ページ移動選択セレクトボックス作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2005/08/10 Rev5.8.10 版数を001とする by 安倍
'************************************************************************
	Dim apintIdx
%>	<select name="selPage" onChange="afMovePage(<%=agstrKensu%>,this.value);">
<%	For apintIdx = 1 To CLng((CLng(agintRcdCnt) + agstrKensu - 1) \ agstrKensu) 
		If apintIdx = CLng(agintRcdNum / agstrKensu + 1) Then	
%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
<%		Else %>
			<option value="<%=apintIdx%>"><%=apintIdx%></option>
<%		End If %>
<%	Next %>
	</select>
<%
End Sub
%>

<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化

// add-sta 2005/09/20 by H.Abe
// ボタン表示状態制御
function ajDisable(bMode)
{
<%	Select Case agintResultFlg
		Case BUTTON_BACK
%>			frmMeisai.btnBefore.disabled = bMode;
<%		Case BUTTON_BOTH
%>			frmMeisai.btnAfter.disabled = bMode;
			frmMeisai.btnBefore.disabled = bMode;
<%		Case BUTTON_NEXT
%>			frmMeisai.btnAfter.disabled = bMode;
<%	End Select
%>
	frmMeisai.selPage.disabled = bMode;
}
// add-end 2005/09/20 by H.Abe
-->
</SCRIPT>


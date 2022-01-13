<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 企業食材単価マスタの明細画面を作成
'*  備考        :
'*  更新履歴    : 2001/05/08 Ver 001 版数を001とする  by 田中
'*              : 2001/12/13 Ver 002 相場品区分によるエラーチェックの方法変更  by 宮城
'*              : 2005/08/08 Rev5.8.8 検索条件追加対応 by 安倍
'*              : 2019/03/28 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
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

//新単価開始日チェック
function afNewTankaChk()
{
	var apstrSystemDate;
	var apstrNewTanka;
	
	//新単価開始日妥当チェック
	<% csChkDate "parent.fraList.document.frmSearch.NewTanka_Year", _
			     "parent.fraList.document.frmSearch.NewTanka_Month", _
			     "parent.fraList.document.frmSearch.NewTanka_Day" %>	
			     
	apstrNewTanka=parent.fraList.document.frmSearch.NewTanka_Year.value + "/" + parent.fraList.document.frmSearch.NewTanka_Month.value + "/" + parent.fraList.document.frmSearch.NewTanka_Day.value;
	apstrSystemDate=document.frmMeisai.hidSysDate.value;
	
	if (apstrSystemDate>apstrNewTanka){
		if (confirm("新単価開始日に過去日付が設定されています。" + "\r" + "よろしいですか？")==false){return false};	
	}	     
	return true;
}
//更新データチェック
function afKoushin_Chk()
{
	var apintIdx;
	var apintKoushinFlg;
	var apFlg=0;
	
	ajDisable(true);

	apintKoushin=0;
	if (document.frmMeisai.hidGyoCnt.value==1)
	{
		//本部売価チェック
		if ((document.frmMeisai.txtHonbuTanKa.value!="") && (document.frmMeisai.txtHonbuTanKa.value!=null))
		{
			if (afChkNumber(document.frmMeisai.txtHonbuTanKa,7,2,10,frmMeisai.hidSoubaKbn,1)==false){return false};
			if (parseFloat(document.frmMeisai.txtHonbuTanKa.value)!=parseFloat(document.frmMeisai.hidHonbuNewTanKa.value))
			{
				apintKoushinFlg=1;
				//本部売価更新フラグを「1」にセット
				document.frmMeisai.hidTenpoUpFlg.value=1;
				document.frmMeisai.hidHonbuUpFlg.value=1;
			}
		}
		//店舗売価チェック
		if ((document.frmMeisai.txtTenpoTanKa.value!="") && (document.frmMeisai.txtTenpoTanKa.value!=null))
		{
			if (afChkNumber(document.frmMeisai.txtTenpoTanKa,7,2,10,frmMeisai.hidSoubaKbn,0)==false){return false};
			if (parseFloat(document.frmMeisai.txtTenpoTanKa.value)!=parseFloat(document.frmMeisai.hidTenpoNewTanKa.value))
			{
				apintKoushinFlg=1;
				//店舗売価更新フラグを「1」にセット
				document.frmMeisai.hidTenpoUpFlg.value=1;
				document.frmMeisai.hidHonbuUpFlg.value=1;
			}
		}
		//if (frmMeisai.hidSoubaKbn.value!=0){
		//	if (Number(document.frmMeisai.txtTenpoTanKa.value)!=Number(document.frmMeisai.txtHonbuTanKa.value)){
		//		alert("相場品は(本部単価=店舗単価)を設定してください");
		//		document.frmMeisai.txtHonbuTanKa.focus();
		//		return false;}
		//}
	}
	else
	{ 
		apintIdx = 0;
		while (apintIdx < document.frmMeisai.hidGyoCnt.value)
		{	
			if (((parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value==""))
				|| ((parent.fraMeisai.document.frmMeisai.txtTenpoTanKa[apintIdx].value!="") && (parent.fraMeisai.document.frmMeisai.txtHonbuTanKa[apintIdx].value=="")))
					{apFlg=1;}
			//本部売価チェック
			if ((document.frmMeisai.txtHonbuTanKa[apintIdx].value!="") && (document.frmMeisai.txtHonbuTanKa[apintIdx].value!=null))
			{
				if (afChkNumber(document.frmMeisai.txtHonbuTanKa[apintIdx],7,2,10,frmMeisai.hidSoubaKbn[apintIdx],1)==false){return false};
				if (parseFloat(document.frmMeisai.txtHonbuTanKa[apintIdx].value)!=parseFloat(document.frmMeisai.hidHonbuNewTanKa[apintIdx].value))
				{
					apintKoushinFlg=1;
					//本部売価更新フラグを「1」にセット
					document.frmMeisai.hidHonbuUpFlg[apintIdx].value=1;
					document.frmMeisai.hidTenpoUpFlg[apintIdx].value=1;
				}
			}
			//店舗売価チェック
			if ((document.frmMeisai.txtTenpoTanKa[apintIdx].value!="") && (document.frmMeisai.txtTenpoTanKa[apintIdx].value!=null))
			{
				if (afChkNumber(document.frmMeisai.txtTenpoTanKa[apintIdx],7,2,10,frmMeisai.hidSoubaKbn[apintIdx],0)==false){return false};
				if (parseFloat(document.frmMeisai.txtTenpoTanKa[apintIdx].value)!=parseFloat(document.frmMeisai.hidTenpoNewTanKa[apintIdx].value))
				{
					apintKoushinFlg=1;
					//店舗売価更新フラグを「1」にセット
					document.frmMeisai.hidHonbuUpFlg[apintIdx].value=1;
					document.frmMeisai.hidTenpoUpFlg[apintIdx].value=1;
				}
			}
			//if (frmMeisai.hidSoubaKbn[apintIdx].value!=0){
			//	if (Number(document.frmMeisai.txtTenpoTanKa[apintIdx].value)!=Number(document.frmMeisai.txtHonbuTanKa[apintIdx].value)){
			//		alert("相場品は(本部単価=店舗単価)を設定してください");
			//		document.frmMeisai.txtHonbuTanKa[apintIdx].focus();
			//		return false;}
			//}
			apintIdx=apintIdx+1;
		}
	}
	
	if (apintKoushinFlg==1){
		apstrRet = confirm("新単価開始日『" + parent.fraList.frmSearch.NewTanka_Year.value + "/" 
					+ parent.fraList.frmSearch.NewTanka_Month.value + "/"
					+ parent.fraList.frmSearch.NewTanka_Day.value + "』で更新後、改頁します。" + "\r" + "よろしいですか？");
		if (apstrRet==true){
			if (afNewTankaChk()==false){return false};
			if ((apFlg==1)==true){alert("両方の売価を設定して下さい");return false;}
			//更新フラグを「1」にセット
			document.frmMeisai.hidKoushinFlg.value=1;
			
		}
		else
			//更新フラグを「0」にセット
			document.frmMeisai.hidKoushinFlg.value=0;
			ajDisable(false)
	}
	
	//新単価開始日の値を取得
	document.frmMeisai.hidYear.value=parent.fraList.document.frmSearch.NewTanka_Year.value;
    document.frmMeisai.hidMonth.value=parent.fraList.document.frmSearch.NewTanka_Month.value;
    document.frmMeisai.hidDay.value=parent.fraList.document.frmSearch.NewTanka_Day.value;
	frmMeisai.submit();
	return true;
}
//数値チェック
function afChkNumber(apCtlNm,aglngKeta,aglngKeta1,aglngKeta2,apSouba,apKubun)
{
	csFuncToHankaku(apCtlNm);															//全角⇒半角
	if (aglngKeta1==0){
		if (csFuncIsNumeric(apCtlNm)==false){return false};								//数値チェック
	}else{
		if (csFuncIsNumeric2(apCtlNm,aglngKeta,aglngKeta1)==false){return false};		//数値チェック
	}
	if (csFuncChkLength(apCtlNm,aglngKeta2)==false){return false};						//桁数チェック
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
	if (document.frmMeisai.hidGyoCnt.value==1){
		document.frmMeisai.txtHonbuTanKa.focus();
	}else{
		document.frmMeisai.txtHonbuTanKa[0].focus();
	} 
}

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	ajDisable(true)
	document.frmMeisai.hidKensakuHoukou.value = 1;
	document.frmMeisai.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.frmMeisai.submit();
}
-->
</script>
</head>
<%
	
	'******変数宣言******
	Dim agstrSysDateTime	'システム日付(yyyy/mm/dd hh:mm:ss)
	Dim agstrSysDate		'システム日付(yyyy/mm/dd)
	
	Dim aglngKigyoCd		'引継企業CD
	Dim agstrKensu			'引継件数
	Dim aglngShiireCd		'引継仕入先CD
	Dim aglngDaibunruiCd	'引継大分類CD
	Dim agstrNewTanka		'引継新単価開始日
	Dim agstrSyokuzaiCodeFrom	'食材CD範囲開始値
	Dim agstrSyokuzaiCodeTo		'食材CD範囲終了値
	Dim agstrSyokuzaiName		'食材名称
	Dim agstrTankaTekiyouKbn	'単価適用区分
	Dim agintKensakuHoukou	'引継検索方向
	Dim agintRcdNumber		'引継表示先頭位置
	Dim agintMode			'引継検索モード
	
	Dim agintGyoCnt			'表示明細行数
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg		'検索結果フラグ
	
	Dim aglngGyosyaMsg		'メッセージ用業者CD
	Dim aglngKigyoMsg		'メッセージ用企業CD
	Dim aglngSyokuzaiMsg	'メッセージ用企業食材CD
	
	
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub


	'******システム日付取得******
	'システム日付(yyyy/mm/dd hh:mm:ss)取得
	agstrSysDateTime=cfSetDatetime()
	
	'システム日付(yyyy/mm/dd)取得
	agstrSysDate=Left(cfSetDatetime(),10)
	
	
	'******引継データ取得******
	'引継企業CD取得
	aglngKigyoCd=Request("hidKigyoCd")
	'引継件数
	agstrKensu=Request("hidKensu")
	'引継仕入先CD
	aglngShiireCd=Request("hidShiireCd")
	'引継大分類CD
	aglngDaibunruiCd=Request("hidDaibunruiCd")
	'引継新単価開始日
    agstrNewTanka=Request("hidYear") & "/" & Right("00" & Request("hidMonth"),2) & "/" & Right("00" & Request("hidDay"),2)
	'単価適用区分
	agstrTankaTekiyouKbn = Request("hidTankaTekiyouKbn")
	'企業食材CD範囲開始値
	agstrSyokuzaiCodeFrom = Request("txtSyokuzaiCodeFrom")
	'企業食材CD範囲終了値
	agstrSyokuzaiCodeTo = Request("txtSyokuzaiCodeTo")
	'企業食材名称
	agstrSyokuzaiName = Request("txtSyokuzaiName")
	'表示明細行数
	agintGyoCnt=Request("hidGyoCnt")
	'引継検索モード
	agintMode=Request("hidMode")
	
	
	'******更新処理・明細表示処理******
	if Request("hidKoushinFlg")=1 then
	'更新処理
		if afUpData() = false then exit sub
	end if
	
	if agintMode=0 then
	'明細表示
		if afGetData() = false then exit sub
	end if
	
end sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData()
'*  版数　　　: 001
'*  機能概要　: M_業者企業食材よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 田中
'*  更新履歴　: 2001/05/18 Ver 002 SQL文に単価アンマッチ時を追加  by 田中
'*  更新履歴　: 2001/05/24 Ver 003 仕入先略称を表示  by 山村
'*  更新履歴　: 2005/08/08 Rev5.8.9 クエリ高速化 by 安倍
'************************************************************************
	
	afGetData = false

	'検索開始レコード位置設定 
	agintKensakuHoukou = Request("hidKensakuHoukou")
	agintRcdNumber = Request("hidRcdNumber")
	aglngTotalData = 0


	'SQL文作成
	xStr = "Select M_業者企業食材.業者CD,"
	xStr = xStr & "M_業者企業食材.企業CD,"
	xStr = xStr & "M_業者企業食材.企業食材CD,"
	xStr = xStr & "企業食材情報.企業食材名称,"
	xStr = xStr & "M_業者企業食材.規格,"
	xStr = xStr & "M_業者企業食材.新単価開始日,"
	xStr = xStr & "M_業者企業食材.本部旧売価,"
	xStr = xStr & "M_業者企業食材.本部新売価,"
	xStr = xStr & "M_業者企業食材.店舗旧売価,"
	xStr = xStr & "M_業者企業食材.店舗新売価,"
	xStr = xStr & "CASE WHEN (M_業者企業食材.業者本部旧売価<>M_業者企業食材.本部旧売価 OR M_業者企業食材.業者本部新売価<>M_業者企業食材.本部新売価 "
	xStr = xStr & "OR M_業者企業食材.業者店舗旧売価<>M_業者企業食材.店舗旧売価 OR M_業者企業食材.業者店舗新売価<>M_業者企業食材.店舗新売価) " 
	xStr = xStr & "THEN 'UNMATCH' ELSE 'MATCH' END,"
	xStr = xStr & "M_仕入先.仕入先略称,相場品区分 "
	xStr = xStr & ",M_業者企業食材.食材ID "
	xStr = xStr & ", CASE WHEN M_業者企業食材.店舗旧単価適用区分 IS NULL THEN '2' ELSE M_業者企業食材.店舗旧単価適用区分 END "
	xStr = xStr & ", CASE WHEN M_業者企業食材.店舗新単価適用区分 IS NULL THEN '2' ELSE M_業者企業食材.店舗新単価適用区分 END "
	xStr = xStr & " from M_業者企業食材"
	xStr = xStr & " left join M_仕入先 on M_業者企業食材.業者CD=M_仕入先.仕入先CD "
	xStr = xStr & " LEFT JOIN M_企業食材 ON (M_業者企業食材.食材ID=M_企業食材.新食材ID OR M_業者企業食材.食材ID=M_企業食材.旧食材ID) "
	xStr = xStr & " AND M_企業食材.企業CD = " & aglngKigyoCd
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,企業食材CD,新食材ID AS 食材ID FROM M_食材地区単価 "
	xStr = xStr & " UNION SELECT 企業CD,企業食材CD,旧食材ID AS 食材ID FROM M_食材地区単価"
	xStr = xStr & " WHERE M_食材地区単価.企業CD = " & aglngKigyoCd & ") M_食材地区単価 "
	xStr = xStr & " ON M_業者企業食材.食材ID = M_食材地区単価.食材ID "
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,企業食材CD,新食材ID AS 食材ID FROM M_食材店舗単価 "
	xStr = xStr & " UNION SELECT 企業CD,企業食材CD,旧食材ID AS 食材ID FROM M_食材店舗単価 "
	xStr = xStr & " WHERE M_食材店舗単価.企業CD = " & aglngKigyoCd & ") M_食材店舗単価  "
	xStr = xStr & " ON M_業者企業食材.食材ID = M_食材店舗単価.食材ID "
	xStr = xStr & " inner join M_企業食材 as 企業食材情報 on M_業者企業食材.企業CD=企業食材情報.企業CD and M_業者企業食材.企業食材CD=企業食材情報.企業食材CD "
	
	xStr = xStr & "where"
	if aglngShiireCd <> "NOSELECT" then
		xStr = xStr & " M_業者企業食材.業者CD=" & aglngShiireCd & " and"
	end if
	xStr = xStr & " M_業者企業食材.企業CD=" & aglngKigyoCd & ""
	if aglngDaibunruiCd <> "NOSELECT" then
		xStr = xStr & " and 企業食材情報.大分類CD=" & aglngDaibunruiCd & ""
	end if
	xStr = xStr & " and M_業者企業食材.企業反映日付 IS NOT NULL and 諸口区分<>1 "
	xStr = xStr & " and (M_食材地区単価.食材ID IS NOT NULL OR M_食材店舗単価.食材ID IS NOT NULL OR M_企業食材.企業CD IS NOT NULL) "
	xStr = xStr & " AND (M_業者企業食材.店舗旧単価適用区分 = " & agstrTankaTekiyouKbn
	xStr = xStr & " OR M_業者企業食材.店舗新単価適用区分 = " & agstrTankaTekiyouKbn & ") "
	' 食材CD(開始値)が設定されているならば
	If agstrSyokuzaiCodeFrom <> "" Then
		xStr = xStr & " AND '" & agstrSyokuzaiCodeFrom & "' <= M_業者企業食材.企業食材CD "
	End If 
	' 食材CD(終了値)が設定されているならば
	If agstrSyokuzaiCodeTo <> "" Then
		xStr = xStr & " AND M_業者企業食材.企業食材CD <= '" & agstrSyokuzaiCodeTo & "' "
	End If
	' 食材名称が設定されているならば
	If agstrSyokuzaiName <> "" Then
'		xStr = xStr & " AND M_業者企業食材.企業食材名称 LIKE '%" & agstrSyokuzaiName & "%' "
		xStr = xStr & " AND 企業食材情報.企業食材名称 LIKE '%" & agstrSyokuzaiName & "%' "
	End If
	xStr = xStr & " order by M_業者企業食材.企業食材CD"
	
'Response.Write xstr

	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agstrResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,agstrKensu,agintRcdNumber,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
	'データ無し処理
		call asMsgHTML(0)
		exit function
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asMsgHTML(1)
		exit function
	case SQL_NG
	'エラー時
		call asMsgHTML(99)
		exit function	
	case else
	'HTML文作成
		call asEditHTML
	end select
	
	afGetData = true
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 明細表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/05/08 Ver 001 版数を001とする  by 田中
'*              : 2001/05/18 Ver 002 単価アンマッチ時のbgcolor変更  by 田中
'*              : 2005/08/9 Rev5.8.9 検索条件追加対応 by 安倍
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apstrColor		'bgcolor
	Dim xTemp
	Dim xIndex
	Dim apOldHonbuTanka
	Dim apOldTenpoTanka
	Dim apOldTankaTekiyouKbn
	Dim apNewHonbuTanka
	Dim apNewTenpoTanka
	Dim apNewTankaTekiyouKbn

	
	'HTML文作成
	%>
	<body onload="CommandRedrawOK();afSet_Focus();">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<div id="Layer_Top" style="position:absolute; width:1015px; z-index:2; top: 5px; left: 0px;">
	<TABLE ALIGN="left" width="990px">

	<!--ボタン・件数部-->
	<%
	'ページ判定処理
	select case agstrResultFlg
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE %>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%">　
					<label style="WIDTH: 75px" width="75px"></label>			
				</td>

	<% '最後のページのときの処理
	case BUTTON_BACK %>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width="75px" 
						onclick="frmMeisai.hidKensakuHoukou.value=2;afKoushin_Chk();">
				</td>

	<% '途中のページのときの処理
	case BUTTON_BOTH %>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width="75px" 
						onclick="frmMeisai.hidKensakuHoukou.value=2;afKoushin_Chk();">
				</td>

	<% '最初のページのときの処理
	case BUTTON_NEXT %>
		<table border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="25%" align="right">　
					<label style="WIDTH: 75px" width="75px">
					</label>
				</td>
	<%
	end select %>
	
				<td width="50%" align="center">
					<table width="200px" border="1" cellspacing="0" cellpadding="0"
						   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
						   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
						   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
						<tr>		
							<td nowrap align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px">
								<font color="white">件数：</font>
								<font color="white"><strong><% = aglngTotalData %></strong></font>
								<font color="white">件</font>
								<select name="selPage" onChange="afMovePage(<%=agstrKensu%>,this.value);">
							<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agstrKensu - 1) \ agstrKensu) 
									If apintIdx = CLng(agintRcdNumber / agstrKensu + 1) Then	
							%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
							<%		Else %>
										<option value="<%=apintIdx%>"><%=apintIdx%></option>
							<%		End If %>
							<%	Next %>
								</select>
								<font color="white">（<% = agintRcdNumber/agstrKensu+1%> / <% = (Clng(aglngTotalData)+agstrKensu-1)\agstrKensu %>ページ）</font>
							</td>
						</tr>	
					</table>	
				</td>
						
				<td width="25%" align="left">

	<%if (agstrResultFlg = BUTTON_BOTH) or (agstrResultFlg = BUTTON_NEXT) then%>
				<input type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" width="75px" 
					onclick="frmMeisai.hidKensakuHoukou.value=1;afKoushin_Chk();">
				</td>
			</tr>
		</table>			
	<%else%>
				</td>
			</tr>
		</table>			
	<%end if%>

	
		<!--見出し部-->
		<table align="left" border="1" cellspacing="1" cellpadding="1" 
			   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
			   WIDTH="998px">
			<tr>
				<td width="10%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">食材ｺｰﾄﾞ</font>
				</td>
				<td width="28%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
					<font color="white">食材名称</font>
				</td>
				<td width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">新単価<br>開始日</font>
				</td>
				<td width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">本部単価</font>
				</td>
				<td width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">本部変更後<br>単価</font>
				</td>
				<td width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color=white>店舗単価</font>
				</td>
				<td width="9%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color=white>単価適用区分</font> <br>
				<%	If agstrTankaTekiyouKbn = 0 Then %>
					<font color=white>(UP率(%))</font>
				<%	ElseIf agstrTankaTekiyouKbn = 1 Then %>
					<font color=white>(UP金額)</font>
				<%	Else %>
					<font color=white>(固定金額)</font>
				<%	End If %>
				</td>
				<td width="8%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗変更後<br>単価</font>
				</td>
				<td width="13%" height="14px" align="center" rowspan="2" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">仕入先名</font>
				</td>
			</tr>
			<tr>
				<td width="18%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">規格</font>
				</td>
				<td width="10%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">相場品区分</font>
				</td>
				<td width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color=white>本部新単価</font>
				</td>
				<td width="8%" height="14px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗新単価</font>
				</td>
			</tr>
		
		</table>
	</TABLE>
	</div>
	<div id="Layer_Bottom" style="position:absolute; width: 1015px; height:80%; overflow: auto;z-index:1; top: 70px; left: 0px;">
		<table align="left" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		   bordercolor		="<% = MASTER_TABLE_BORDERCOLOR %>" 
		   bordercolordark	="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
		   bordercolorlight	="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
		   WIDTH="998px">
		<!--明細部-->
	<%	apintIdx = 0
		
		Do until apintIdx > ubound(agstrTblData,2)
			' 本部旧単価を設定
			apOldHonbuTanka=cfSetZero(agstrTblData(6,apintIdx))
			' 店舗旧単価を設定
			apOldTenpoTanka=cfSetZero(agstrTblData(8,apintIdx))
			' 店舗旧単価適用区分を設定
			apOldTankaTekiyouKbn=CLng(agstrTblData(14,apintIdx))
			' 本部新単価を設定
			apNewHonbuTanka=cfSetZero(agstrTblData(7,apintIdx))
			' 店舗新単価を設定
			apNewTenpoTanka=cfSetZero(agstrTblData(9,apintIdx))
			' 店舗新単価適用区分を設定
			apNewTankaTekiyouKbn=CLng(agstrTblData(15,apintIdx))
		
			'単価アンマッチ時のbgcolor変更 Ver 002 by 田中
			if agstrTblData(10,apintIdx) = "UNMATCH" then
				apstrColor = MASTER_TABLE_SUBFIELD
			else
				apstrColor = MASTER_TABLE_FIELD
			end if
		
			select case cint(agstrTblData(12,apintIdx))
			case 1
				xTemp="相場品(通常)"
			case 2
				xTemp="相場品"
			case else
				xTemp=""
			end select
			if ubound(agstrTblData,2)=0 then
				xIndex=""
			else
				xIndex="[" & apintIdx & "]"
			end if
	%>
			<tr height="10px" bgcolor="<% = apstrColor %>">
				<!--企業食材コード-->
				<td width="10%" height="10px" rowspan="2" align="right"><% = agstrTblData(2,apintIdx) %>
					<input type="hidden" name="hidSyokuzaiCd" value="<% = agstrTblData(2,apintIdx) %>">
				</td>
				<!--企業食材名称-->
				<td width="28%" height="10px" colspan="2"><% = cfHtmlEnc(cfSetSpace(agstrTblData(3,apintIdx))) %></td>
				<!--新単価開始日-->
				<td width="8%" height="10px" rowspan="2">
				<%if agstrTblData(5,apintIdx) = "9999/99/99" then%>
					&nbsp;</td>
				<%else%>
					<% = cfSetSpace(agstrTblData(5,apintIdx)) %></td>
				<%end if%>
				<!--本部旧売価-->
				<td width="8%" height="10px" align="right"><%=Formatnumber(apOldHonbuTanka,2,-1,0,0)%></td>
				<!--本部変更後単価-->
				<td width="8%" height="20px" rowspan="2">
					<input name="txtHonbuTanKa" maxlength="10" value="" style="width: 100%;height: 20px;text-align:right" 
					onchange="if (((document.frmMeisai.txtTenpoTanKa<%=xIndex%>.value==0||document.frmMeisai.txtTenpoTanKa<%=xIndex%>.value=='')==true) && <%=agstrTankaTekiyouKbn%> == 2)
					{document.frmMeisai.txtTenpoTanKa<%=xIndex%>.value=this.value;}" onfocus="this.focus();">
				</td>
				<!--店舗旧売価-->
				<td width="8%" height="10px" align="right">
					<%=Formatnumber(afCalcTenpoTanka(apOldHonbuTanka,apOldTenpoTanka,apOldTankaTekiyouKbn),2,-1,0,0)%>
				</td>
				<!-- 旧単価適用区分 -->
				<td width="9%" height="10px" align="center">
					<% Call asTankaTekiyouKbnHTML(apOldTankaTekiyouKbn) %>
				</td>
				<!--店舗変更後単価-->
				<td width="8%" height="10px" rowspan="2">
					<input name="txtTenpoTanKa" maxlength="10" value="" style="width: 100%;height: 20px;text-align:right" onfocus="this.focus();">
				</td>
				<!--仕入先略称-->
				<td width="13%" rowspan="2"><% = cfHtmlEnc(cfSetSpace(agstrTblData(11,apintIdx))) %></td>
			</tr>
			<tr height="10px" bgcolor="<% = apstrColor %>">
				<!--規格-->
				<td width="18%" height="10px"><% = cfHtmlEnc(cfSetSpace(agstrTblData(4,apintIdx))) %></td>
				<!--相場品区分-->
				<td width="10%" height="10px" align="center"><% = cfSetSpace(xTemp) %>
					<input type="hidden" name="hidSoubaKbn" value="<%=agstrTblData(12,apintIdx)%>"></td>
				<!--本部新売価-->
				<td width="8%" height="10px" align="right"><% = Formatnumber(cfSetZero(agstrTblData(7,apintIdx)),2,-1,0,0) %>
					<input type="hidden" name="hidHonbuNewTanKa" value="<% = Formatnumber(cfSetZero(agstrTblData(7,apintIdx)),2,-1,0,0) %>">
				</td>
				<!--店舗新売価-->
				<td width="8%" height=10px align="right">
					<%=Formatnumber(afCalcTenpoTanka(apNewHonbuTanka,apNewTenpoTanka,apNewTankaTekiyouKbn),2,-1,0,0)%>
					<input type="hidden" name="hidTenpoNewTanKa" value="<%=Formatnumber(apNewTenpoTanka,2,-1,0,0)%>">
				</td>
				<!-- 旧単価適用区分 -->
				<td width="90px" height="10px" align="center">
					<% Call asTankaTekiyouKbnHTML(apNewTankaTekiyouKbn) %>
				</td>
				<input type="hidden" name="hidGyosyaCd" value="<% = agstrTblData(0,apintIdx) %>">	<!--業者CD-->
				<input type="hidden" name="hidHonbuUpFlg" value="0">								<!--本部売価更新フラグ-->			
				<input type="hidden" name="hidTenpoUpFlg" value="0">								<!--店舗売価更新フラグ-->		
				<input type="hidden" name="hidID" value="<% = agstrTblData(13,apintIdx) %>">
			</tr>

		<%	apintIdx = apintIdx + 1
		Loop
		
		agintGyoCnt = apintIdx	
%>
		</table>
	
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidKensu" value="<% = agstrKensu %>">
		<input type="hidden" name="hidShiireCd" value="<% = aglngShiireCd %>">
		<input type="hidden" name="hidDaibunruiCd" value="<% =aglngDaibunruiCd %>">
		<input type="hidden" name="hidNewTankaDate" value="<% = agstrNewTanka %>">
		<input type="hidden" name="hidYear" value="<% = Request("hidYear") %>">
		<input type="hidden" name="hidMonth" value="<% = Right("00" & Request("hidMonth"),2) %>">
		<input type="hidden" name="hidDay" value="<% = Right("00" & Request("hidDay"),2) %>">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNumber %>">
		<input type="hidden" name="hidGyoCnt" value="<% = agintGyoCnt %>">
		<input type="hidden" name="hidKoushinFlg" value="0">
		<input type="hidden" name="hidMode" value="0">
		<input type="hidden" name="hidMeisaiCnt" value="<% = ubound(agstrTblData,2) %>">
		<input type="hidden" name="hidSysDate" value="<% = agstrSysDate %>">
		<input type="hidden" name="txtSyokuzaiCodeFrom" value="<%=agstrSyokuzaiCodeFrom%>">
		<input type="hidden" name="txtSyokuzaiCodeTo" value="<%=agstrSyokuzaiCodeTo%>">
		<input type="hidden" name="txtSyokuzaiName" value="<%=agstrSyokuzaiName%>">
		<input type="hidden" name="hidTankaTekiyouKbn" value="<%=agstrTankaTekiyouKbn%>">
	
	</div>
	</form>
	</center>
	</body>
	</html>
	
<%
end sub
%>

<%
function afUpData()
'************************************************************************
'*  関数名　　: function afUpData() 
'*  版数　　　: 002
'*  機能概要　: 企業新単価の更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 田中
'*            : 2005/08/09 Rev5.8.9 検索条件追加対応 by 安倍
'*            : 2019/03/28 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apstrTemp		'新単価開始日格納変数
	
	on Error Resume next
	
	afUpData = false

	'データベース接続
	call cfConnectDatabase

	for apintIdx=1 to cint(agintGyoCnt)
		
		'本部売価更新フラグ=1 or 店舗売価更新フラグ=1の場合のみ更新処理を行う
		if	(Request("hidHonbuUpFlg")(apintIdx)=1) or (Request("hidTenpoUpFlg")(apintIdx)=1) then
			xStr ="Select 新単価開始日 from M_業者企業食材" 
			xStr = xStr & " where 食材ID = " & request("hidID")(apintIdx)
			agstrResultFlg = cfGetSearchData(xStr,apstrTemp,false)

			select case agstrResultFlg
			case SQL_DATA_NONE
			'データがすでに削除されている時の処理
				'メッセージ用変数にデータ格納
				aglngGyosyaMsg=Request("hidGyosyaCd")(apintIdx)
				aglngKigyoMsg=Request("hidKigyoCd")
				aglngSyokuzaiMsg=Request("hidSyokuzaiCd")(apintIdx)
				
				call asMsgHTML(2)
				'データベース接続解除
				call cfCloseDatabase
				exit function
				
			case SQL_NG
			'エラー時
				call asMsgHTML(99)
				'データベース接続解除
				call cfCloseDatabase
				exit function
				
			case else
			'データが存在する場合のみ更新
				'データ更新
				xStr = " UPDATE M_業者企業食材 SET" 
				xStr = xStr & " 新単価開始日='" & agstrNewTanka & "'"			'新単価開始日
				xStr = xStr & ",企業反映ﾕｰｻﾞID='" & Session("LogonID") & "'"		'企業反映ﾕｰｻﾞID
				xStr = xStr & ",企業反映日付='" & agstrSysDateTime & "'"			'企業反映日付
				xStr = xStr & ",企業更新ﾌﾗｸﾞ=1"									'企業更新ﾌﾗｸﾞ【1:更新済み】
				if Request("hidHonbuUpFlg")(apintIdx)=1 then
					xStr = xStr & ",本部新売価=" & Formatnumber(Request("txtHonbuTanKa")(apintIdx),2,-1,0,0)	'本部新売価
				end if
				if Request("hidTenpoUpFlg")(apintIdx)=1 then
					xStr = xStr & ",店舗新売価 =" & Formatnumber(Request("txtTenpoTanKa")(apintIdx),2,-1,0,0)'店舗新売価
				end if
				if apstrTemp <= left(agstrSysDateTime,10) then
					xStr = xStr & ",前回新単価開始日=新単価開始日"
					xStr = xStr & ",店舗旧単価適用区分 = 店舗新単価適用区分"
					xStr = xStr & ",店舗新単価適用区分 = " & agstrTankaTekiyouKbn
					if Request("hidHonbuUpFlg")(apintIdx)=1 then
						xStr = xStr & ",本部旧売価=本部新売価" 	 				'本部旧売価
						xStr = xStr & ",前回本部新売価=本部新売価"
						xStr = xStr & ",前回本部旧売価=本部旧売価"
					end if
					if Request("hidTenpoUpFlg")(apintIdx)=1 then
						xStr = xStr & ",店舗旧売価=店舗新売価" 	 				'店舗旧売価
						xStr = xStr & ", 前回店舗新売価 = CASE WHEN 店舗新単価適用区分 = 0 THEN 本部新売価 + (本部新売価 * (店舗新売価 / 100)) "
						xStr = xStr & "                       WHEN 店舗新単価適用区分 = 1 THEN 本部新売価 + 店舗新売価 "
						xStr = xStr & " 					  WHEN 店舗新単価適用区分 <> 0 OR 店舗新単価適用区分 <> 1 THEN 店舗新売価 END "
						xStr = xStr & ", 前回店舗旧売価 = CASE WHEN 店舗旧単価適用区分 = 0 THEN 本部旧売価 + (本部旧売価 * (店舗旧売価 / 100)) "
						xStr = xStr & "                       WHEN 店舗旧単価適用区分 = 1 THEN 本部旧売価 + 店舗旧売価 "
						xStr = xStr & " 					  WHEN 店舗旧単価適用区分 <> 0 OR 店舗旧単価適用区分 <> 1 THEN 店舗旧売価 END "
					end if	
				end if
                xStr = xStr & " ,最終更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
                xStr = xStr & " ,最終更新日付 = '" & agstrSysDateTime & "' "
                xStr = xStr & " ,最終更新利用者区分 = '" & SESSION("ComType") & "' "
                xStr = xStr & " ,最終更新ｽﾃｰﾀｽ = 10 "
				xStr = xStr & " from M_業者企業食材 left join M_企業仕入先 on "
				xStr = xStr & " M_業者企業食材.企業CD = M_企業仕入先.企業CD "
				xStr = xStr & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD "
				xStr = xStr & " where 食材ID = " & Request("hidID")(apintIdx)
				
				objConn.execute xStr,aglngTotalData

				'ﾛｸﾞ出力
				if ERR.NUMBER=0 then
					'更新成功
					call csInsLog(1,xStr,aglngTotalData,ERR.NUMBER,ERR.DESCRIPTION,false)
				else
					'更新失敗
					call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,false)
					agintMode = 99
					exit for
				end if
				
				xStr = " UPDATE M_業者企業食材 SET" 
				xStr = xStr & " M_業者企業食材.業者新単価開始日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN 新単価開始日 ELSE M_業者企業食材.業者新単価開始日 END "
				xStr = xStr & ",M_業者企業食材.業者本部新売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN 本部新売価 ELSE M_業者企業食材.業者本部新売価 END "
				xStr = xStr & ",M_業者企業食材.業者店舗新売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN 店舗新売価 ELSE M_業者企業食材.業者店舗新売価 END "
				xStr = xStr & ",M_業者企業食材.業者本部旧売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN 本部旧売価 ELSE M_業者企業食材.業者本部旧売価 END "
				xStr = xStr & ",M_業者企業食材.業者店舗旧売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN 店舗旧売価 ELSE M_業者企業食材.業者店舗旧売価 END "
				xStr = xStr & ",M_業者企業食材.業者前回新単価開始日 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN M_業者企業食材.前回新単価開始日 ELSE M_業者企業食材.業者前回新単価開始日 END "
				xStr = xStr & ",M_業者企業食材.業者前回本部新売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN M_業者企業食材.前回本部新売価 ELSE M_業者企業食材.業者前回本部新売価 END "
				xStr = xStr & ",M_業者企業食材.業者前回本部旧売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN M_業者企業食材.前回本部旧売価 ELSE M_業者企業食材.業者前回本部旧売価 END "
				xStr = xStr & ",M_業者企業食材.業者前回店舗新売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN M_業者企業食材.前回店舗新売価 ELSE M_業者企業食材.業者前回店舗新売価 END "
				xStr = xStr & ",M_業者企業食材.業者前回店舗旧売価 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 is null "
				xStr = xStr & " THEN M_業者企業食材.前回店舗旧売価 ELSE M_業者企業食材.業者前回店舗旧売価 END "				
				xStr = xStr & ",M_業者企業食材.業者店舗旧単価適用区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 IS NULL "
				xStr = xStr & " THEN M_業者企業食材.店舗旧単価適用区分 ELSE M_業者企業食材.業者店舗旧単価適用区分 END "
				xStr = xStr & ",M_業者企業食材.業者店舗新単価適用区分 = CASE WHEN M_企業仕入先.発注区分 > 2 OR M_業者企業食材.登録日付 = '' OR M_業者企業食材.登録日付 IS NULL "
				xStr = xStr & " THEN M_業者企業食材.店舗新単価適用区分 ELSE M_業者企業食材.業者店舗新単価適用区分 END "
				xStr = xStr & " from M_業者企業食材 left join M_企業仕入先 on "
				xStr = xStr & " M_業者企業食材.企業CD = M_企業仕入先.企業CD "
				xStr = xStr & " AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD "
				xStr = xStr & " where 食材ID = " & Request("hidID")(apintIdx)
				objConn.execute xStr,aglngTotalData

				'ﾛｸﾞ出力
				if ERR.NUMBER=0 then
					'更新成功
					call csInsLog(1,xStr,aglngTotalData,ERR.NUMBER,ERR.DESCRIPTION,false)
				else
					'更新失敗
					call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,false)
					agintMode = 99
					exit for
				end if
				
			end select
			
		end if

	next
	
	
	'データベース接続解除
	call cfCloseDatabase
	
	afUpData = true
	
	'メッセージ表示
	if agintMode=99 then
		'検索モードが「99」の場合は更新失敗
		call asMsgHTML(3)
	else
		if agintMode=0 then
			'検索モードが「0」の場合はメッセージ表示無し
			exit function
		else
			'検索モードが「1」の場合はメッセージ表示有り
			call asMsgHTML(4)
		end if
	end if

end function
%>

<%
Sub asMsgHTML(apintMsgCd)
'************************************************************************
'*  関数名　　: Sub asMsgHTML(apintMsgCd) 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示時のHTML文作成
'*  引数　　　: apintMsgCd :メッセージの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 田中
'************************************************************************
	Dim apstrMsg  'メッセージ
	
	'メッセージ分別
	select case apintMsgCd
		case 0
			apstrMsg = "検索データはありませんでした"
		case 1
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 2
			apstrMsg = "業者コード「" & aglngGyosyaMsg & "」・企業コード「" & aglngKigyoMsg & "」・<br>"
			apstrMsg = apstrMsg & "企業食材コード「'" & aglngSyokuzaiMsg & "'」は、他のユーザにより<br>"
			apstrMsg = apstrMsg & "データが削除されています"
		case 3
			apstrMsg = "更新に失敗しました"
		case 4
			apstrMsg = "更新が終了しました"
		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>
	<body onload="CommandRedrawNone();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red" size="4"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
	</body>
	</html>
	
<%
end sub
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
'*  更新履歴　: 2005/08/09 Rev5.8.9 版数を001とする by 安倍
'************************************************************************
	' 検索条件に設定されている適用区分と一致しないならば
	If CLng(agstrTankaTekiyouKbn) <> apintKbn Then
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
%>
<%
End Sub
%>

<%
Function afCalcTenpoTanka(apHonbuTanka,apTenpoTanka,apTankaTekiyouKbn)
'************************************************************************
'*  関数名　　: Function afCalcTenpoTanka(apHonbuTanka,apTenpoTanka,apTankaTekiyouKbn)
'*  機能概要　: 新(旧)店舗単価を単価適用区分から計算
'*  引数　　　: apHonbuTanka		: 新(旧)本部単価
'*            : apTenpoTanka		: 新(旧)店舗単価
'*            : apTankaTekiyouKbn	: 店舗単価適用区分
'*  戻り値　　: 単価適用区分から計算した店舗単価
'*  備考　　　:
'*  更新履歴　: 2005/08/09 Rev5.8.9 版数を001とする by 安倍
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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

<!-- add-sta 2005/09/20 by H.Abe -->
<SCRIPT Language="JavaScript">
<!--
// ボタン表示状態制御
function ajDisable(bMode)
{
    if(bMode){
        <%  Select Case agstrResultFlg
                Case BUTTON_BACK
        %>          frmMeisai.btnBefore.setAttribute("disabled", true);
        <%      Case BUTTON_BOTH
        %>          frmMeisai.btnAfter.setAttribute("disabled", true);
                    frmMeisai.btnBefore.setAttribute("disabled", true);
        <%      Case BUTTON_NEXT
        %>          frmMeisai.btnAfter.setAttribute("disabled", true);
        <%  End Select
        %>
            frmMeisai.selPage.setAttribute("disabled", true);
    }
    else {
        <%	Select Case agstrResultFlg
                Case BUTTON_BACK
        %>          frmMeisai.btnBefore.removeAttribute("disabled");
        <%      Case BUTTON_BOTH
        %>          frmMeisai.btnAfter.removeAttribute("disabled");
                    frmMeisai.btnBefore.removeAttribute("disabled");
        <%      Case BUTTON_NEXT
        %>          frmMeisai.btnAfter.removeAttribute("disabled");
        <%  End Select
        %>
            frmMeisai.selPage.removeAttribute("disabled");
    }
}
-->
</SCRIPT>
<!-- add-end 2005/09/20 by H.Abe -->


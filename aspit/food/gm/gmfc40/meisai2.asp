<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : meisai2.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2005/12/16 Ver 001 版数を001とする  by toho大森
'*              : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg(jFlg,jCnt)
{
	asBtnDisable(1);
	
	frmIchiran.hidKensakuHoukou.value=jFlg;
	if(frmIchiran.hidUpdPhase.value==1){
		if (confirm("編集されています、更新しますか？")){
			//更新して次のページへ
			if (afChkYusenJuni(jCnt) == true){	//優先順位チェック
				frmIchiran.hidUpFlg.value=1;
				frmIchiran.submit();
				return true;
			}else
				asBtnDisable(0);
				return false;
		}else{
			asBtnDisable(0);
			return false;
		}
	}
	frmIchiran.submit();
	return;

}

//更新ボタン押下時のメッセージ
function afUpdateMsg(apRecCnt)
{
	asBtnDisable(1);
	if (confirm("更新しますか？")==false){
		asBtnDisable(0);
		return false;
	}
	//更新して次のページへ
//	if (afChkYusenJuni(apRecCnt)==false){	//優先順位チェック
//		return false;
//	}
	frmIchiran.hidUpFlg.value=2;
	frmIchiran.submit();		
	return true;
}

//更新データチェック
function afChkYusenJuni(jCnt)
{
	frmIchiran.hidUpFlg.value=1;
	frmIchiran.submit();		
	return true;
}

function asBtnDisable(xFlg){
	if (xFlg == 1){
		if(frmIchiran.button1 != undefined){
			frmIchiran.button1.disabled = true;
		}
		if(frmIchiran.button2 != undefined){
			frmIchiran.button2.disabled = true;
		}
		if(frmIchiran.selPage != undefined){
			frmIchiran.selPage.disabled = true;
		}
		if(frmIchiran.btnUpd != undefined){
			frmIchiran.btnUpd.disabled = true;
		}
		if(frmIchiran.btnNext != undefined){
			frmIchiran.btnNext.disabled = true;
		}
		if(frmIchiran.btnBack != undefined){
			frmIchiran.btnBack.disabled = true;
		}
	}else{
		if(frmIchiran.button1 != undefined){
			frmIchiran.button1.disabled = false;
		}
		if(frmIchiran.button2 != undefined){
			frmIchiran.button2.disabled = false;
		}
		if(frmIchiran.selPage != undefined){
			frmIchiran.selPage.disabled = false;
		}
		if(frmIchiran.btnUpd != undefined){
			frmIchiran.btnUpd.disabled = false;
		}
		if(frmIchiran.btnNext != undefined){
			frmIchiran.btnNext.disabled = false;
		}
		if(frmIchiran.btnBack != undefined){
			frmIchiran.btnBack.disabled = false;
		}
	}
}

<%
	call csFuncIsNumeric2
	call csFuncToHankaku
%>
//-->
</script>
</head>
<%

Dim apintRcdNum				'レコードナンバー
Dim agstrTblData()			'検索結果データ
Dim agblnResultFlg			'検索結果フラグ
	
Dim aplngKigyoCd			'引継企業CD
Dim aplngHBunruiCd			'引継発注分類CD
Dim aplngHBunruiNm			'引継発注分類名称
Dim aplngHBunruiKb			'引継発注分類区分
Dim aplngShiboriKb			'引継絞込区分
	
Dim aglngTotalData			'検索データ総数
Dim apintHyojiKensu			'明細部に表示件数
Dim apintHattyubunruiDelTenpoFlg '発注分類管理店舗削除対象フラグ （0:なし 1:あり）

	'メイン
	call Main
	
sub Main()


	'セッションチェック
	if not cfSessionChk then exit sub
	
	'企業CD
	aplngKigyoCd = Session("Wk_ComCD")
	'発注分類コード
	aplngHBunruiCd = Request("txtHBunruiCd")
	'発注分類名称
	aplngHBunruiNm = Request("txtHBunruiNm")
	'発注分類区分
	aplngHBunruiKb = Request("rdoHbunruiKb")
	'絞込区分
	aplngShiboriKb = Request("hidShiboriKb")
	'表示件数				
	apintHyojiKensu = Request("selKensu")
'	apintHyojiKensu = 10
	'検索開始レコード位置設定
	apintRcdNum = clng(Request("hidRcdNumber"))

'Response.Write "aplngHBunruiCd:" & aplngHBunruiCd & "<BR>"
'Response.Write "aplngHBunruiKb:" & aplngHBunruiKb & "<BR>"
'Response.Write "aplngShiboriKb:" & aplngShiboriKb & "<BR>"
'Response.END
	
	select case Request("hidUpFlg")
	'前／次ページボタン押下時（更新あり）	
	case "1"
		'①データ更新
		if Not(afUpdate) then exit sub
		'②明細表示
		call asMeisaiHTML

	'更新ボタン押下時
	case "2"
		'①データ更新
		if Not(afUpdate) then exit sub
		'②更新終了のHTML表示
		call asErrorHTML(1)

	'初期表示、前／次ページボタン押下時（更新なし）	
	case else
		'店舗削除対象企業
		call asHattyubunruiTenpoDelTaisyo
		'明細表示
		call asMeisaiHTML	
	end select

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/12/16 Ver 001 版数を001とする  by toho大森
'*  更新履歴  : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************

	'SQL文作成
	'発注分類区分によって業態／店舗切り分け
	if aplngHBunruiKb = "0" then
		xStr ="SELECT M_業態.業態CD"
		xStr = xStr & ",M_業態.業態名称"
		xStr = xStr & ",M_業態発注分類.発注分類名称"
		xStr = xStr & " FROM (SELECT * FROM M_業態 WHERE 企業CD=" & aplngKigyoCd & ") M_業態"
		select case aplngShiboriKb
		case "0"	'全件
			xStr = xStr & " LEFT JOIN"
			xStr = xStr & "      (SELECT * FROM M_業態発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
			xStr = xStr & " M_業態発注分類 ON M_業態.企業CD=M_業態発注分類.企業CD"
			xStr = xStr & "              AND M_業態.業態CD=M_業態発注分類.業態CD"
		case "1"	'発注分類ありのみ
			xStr = xStr & " INNER JOIN"
			xStr = xStr & "      (SELECT * FROM M_業態発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
			xStr = xStr & " M_業態発注分類 ON M_業態.企業CD=M_業態発注分類.企業CD"
			xStr = xStr & "              AND M_業態.業態CD=M_業態発注分類.業態CD"
		case "2"	'発注分類なしのみ
			xStr = xStr & " LEFT JOIN"
			xStr = xStr & "      (SELECT * FROM M_業態発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
			xStr = xStr & " M_業態発注分類 ON M_業態.企業CD=M_業態発注分類.企業CD"
			xStr = xStr & "              AND M_業態.業態CD=M_業態発注分類.業態CD"
			xStr = xStr & " WHERE M_業態.業態CD NOT IN "
			xStr = xStr & "      (SELECT 業態CD FROM M_業態発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
		end select
		xStr = xStr & " ORDER BY M_業態.業態CD"
	else
		xStr ="SELECT M_店舗.店舗CD"
		xStr = xStr & ",M_店舗.店舗名称"
		xStr = xStr & ",M_発注分類.発注分類名称"
		xStr = xStr & ",(CASE WHEN M_発注分類店舗削除.店舗CD IS NULL THEN 0 ELSE 1 END) 店舗削除 "
		xStr = xStr & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & ") M_店舗"
		select case aplngShiboriKb
		case "0"	'全件
			xStr = xStr & " LEFT JOIN"
			xStr = xStr & "      (SELECT * FROM M_発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
			xStr = xStr & " M_発注分類 ON M_店舗.企業CD=M_発注分類.企業CD"
			xStr = xStr & "           AND M_店舗.店舗CD=M_発注分類.店舗CD"
			xStr = xStr & " LEFT JOIN "
			xStr = xStr & "      (SELECT * FROM M_発注分類店舗削除 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) M_発注分類店舗削除 "
			xStr = xStr & " ON M_発注分類.企業CD = M_発注分類店舗削除.企業CD "
			xStr = xStr & " AND	M_発注分類.店舗CD=M_発注分類店舗削除.店舗CD "
			xStr = xStr & " AND	M_発注分類.発注分類CD=M_発注分類店舗削除.発注分類CD "
		case "1"	'発注分類ありのみ
			xStr = xStr & " INNER JOIN"
			xStr = xStr & "      (SELECT * FROM M_発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
			xStr = xStr & " M_発注分類 ON M_店舗.企業CD=M_発注分類.企業CD"
			xStr = xStr & "           AND M_店舗.店舗CD=M_発注分類.店舗CD"
			xStr = xStr & " LEFT JOIN "
			xStr = xStr & "      (SELECT * FROM M_発注分類店舗削除 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) M_発注分類店舗削除 "
			xStr = xStr & " ON M_発注分類.企業CD = M_発注分類店舗削除.企業CD "
			xStr = xStr & " AND	M_発注分類.店舗CD=M_発注分類店舗削除.店舗CD "
			xStr = xStr & " AND	M_発注分類.発注分類CD=M_発注分類店舗削除.発注分類CD "
		case "2"	'発注分類なしのみ
			xStr = xStr & " LEFT JOIN"
			xStr = xStr & "      (SELECT * FROM M_発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
			xStr = xStr & " M_発注分類 ON M_店舗.企業CD=M_発注分類.企業CD"
			xStr = xStr & "           AND M_店舗.店舗CD=M_発注分類.店舗CD"
			xStr = xStr & " LEFT JOIN "
			xStr = xStr & "      (SELECT * FROM M_発注分類店舗削除 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) M_発注分類店舗削除 "
			xStr = xStr & " ON M_発注分類.企業CD = M_発注分類店舗削除.企業CD "
			xStr = xStr & " AND	M_発注分類.店舗CD=M_発注分類店舗削除.店舗CD "
			xStr = xStr & " AND	M_発注分類.発注分類CD=M_発注分類店舗削除.発注分類CD "
			xStr = xStr & " WHERE M_店舗.店舗CD NOT IN "
			xStr = xStr & "      (SELECT 店舗CD FROM M_発注分類 "
			xStr = xStr & "       WHERE 企業CD=" & aplngKigyoCd
			xStr = xStr & "       AND   発注分類CD=" & aplngHBunruiCd
			xStr = xStr & "      ) "
		end select
		xStr = xStr & " ORDER BY M_店舗.店舗CD"
	end if
'Response.Write xStr
'Response.END

	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),apintHyojiKensu,apintRcdNum,aglngTotalData,agstrTblData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number, "asMeisaiHTML(meisai2.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
		call asErrorHTML(SQL_NG)
		exit sub
	case else
	'HTML文作成
		call asEditHTML
	end select	
	
End sub
%>
<%
Sub asHattyubunruiTenpoDelTaisyo()
'************************************************************************
'*  関数名　　: Sub asHattyubunruiTenpoDelTaisyo() 
'*  版数　　　: 001
'*  機能概要　: 発注分類管理対象企業判断
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.7.23 新規作成 by tamura
'************************************************************************
Dim xResultFlg
Dim xTblData()
Dim xTotalData

	'SQL文作成

	xStr ="SELECT 企業CD "
	xStr = xStr & " FROM MNT_発注分類管理 "
	xStr = xStr & " where 企業CD =" & aplngKigyoCd


	'検索データの取得
	xResultFlg = cfMkArraySearchData(xStr,xTotalData,xTblData,true)
	select case xResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		apintHattyubunruiDelTenpoFlg = 0
		exit sub
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number, "asHattyubunruiTenpoDelTaisyo(meisai2.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfc40")
		call asErrorHTML(SQL_NG)
		exit sub
	case else
	'HTML文作成
		apintHattyubunruiDelTenpoFlg = 1
	end select	
	
End sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2005/12/16 Ver 001 版数を001とする  by toho大森
'*              : Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xRow			'ｲﾝﾃﾞｯｸｽ
Dim xSelect(4)	
Dim xCheck
Dim xYusen
Dim xPhaseHtml

	'改ページボタン表示判別
	select case agblnResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 70px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 70px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 70px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 70px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	end select

'HTML作成
%>
<script language="JavaScript">
<!--

function MovePage(xNum)
{
	asBtnDisable(1);
	if(frmIchiran.hidUpdPhase.value==1){
		if (confirm("編集されています、更新しますか？")){
				frmIchiran.hidKensakuHoukou.value=1;
				frmIchiran.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
				frmIchiran.hidUpFlg.value=1;
				frmIchiran.submit();
		}else{
			asBtnDisable(0);
			frmIchiran.selPage.options[<%=clng(apintRcdNum)/clng(apintHyojiKensu)%>].selected = true;
			return false;
		}
	}else{
		frmIchiran.hidKensakuHoukou.value=1;
		frmIchiran.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
		frmIchiran.submit();
	}
}

var popHelp;
function ajPop()
{
	asWindowChk();
	
	var url
	var option
	url = 'pop.asp'

	option = 'width=680,height=180,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)

}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

//-->
</script>
<script language="JavaScript">
<!--

//全選択
function zensentaku()
{
	asBtnDisable(1);
	document.frmIchiran.hidUpdPhase.value=1;
	
	if(frmIchiran.rdoHbunruiKb.value == 0){
	//業態時
		if (<% = ubound(agstrTblData,2) + 1%>==1){
			document.frmIchiran.elements["chkSentaku"].checked = true;
			document.frmIchiran.elements["hidSentaku"].value='on';
		}else{
			for (i=0; i<<% = ubound(agstrTblData,2) + 1%>; i++){
			document.frmIchiran.elements["chkSentaku"][i].checked = true;
			document.frmIchiran.elements["hidSentaku"][i].value='on';}
		}
	}else{
	//店舗時		
		if (confirm('{全選択}を行います。\n項目「選択」に適用する場合は "OK" を\n項目「店舗削除」に適用する場合は "キャンセル" を押下してください。')==true){
			if (<% = ubound(agstrTblData,2) + 1%>==1){
				document.frmIchiran.elements["chkSentaku"].checked = true;
				document.frmIchiran.elements["hidSentaku"].value='on';
			}else{
				for (i=0; i<<% = ubound(agstrTblData,2) + 1%>; i++){
				document.frmIchiran.elements["chkSentaku"][i].checked = true;
				document.frmIchiran.elements["hidSentaku"][i].value='on';}
			}
		}else{
			if (<% = ubound(agstrTblData,2) + 1%>==1){
				document.frmIchiran.elements["chkDelTenpoSentaku"].checked = true;
				document.frmIchiran.elements["hidDelTenpoSentaku"].value='on';
			}else{
				for (i=0; i<<% = ubound(agstrTblData,2) + 1%>; i++){
				document.frmIchiran.elements["chkDelTenpoSentaku"][i].checked = true;
				document.frmIchiran.elements["hidDelTenpoSentaku"][i].value='on';}
			}
		}
	}
	asBtnDisable(0);
}
//全選択解除
function zensentaku_off()
{
	asBtnDisable(1);
	document.frmIchiran.hidUpdPhase.value=1;
	
	if(frmIchiran.rdoHbunruiKb.value == 0){
	//業態時		
		if (<% = ubound(agstrTblData,2) + 1%>==1){
			document.frmIchiran.elements["chkSentaku"].checked = false;
			document.frmIchiran.elements["hidSentaku"].value='';
		}else{
			for (i=0; i<<% = ubound(agstrTblData,2) + 1%>; i++){
			document.frmIchiran.elements["chkSentaku"][i].checked = false;
			document.frmIchiran.hidSentaku[i].value='';}
		}	
	}else{
	//店舗時
		if (confirm('{選択解除}を行います。\n項目「選択」に適用する場合は "OK" を\n項目「店舗削除」に適用する場合は "キャンセル" を押下してください。')==true){
			if (<% = ubound(agstrTblData,2) + 1%>==1){
				document.frmIchiran.elements["chkSentaku"].checked = false;
				document.frmIchiran.elements["hidSentaku"].value='';
			}else{
				for (i=0; i<<% = ubound(agstrTblData,2) + 1%>; i++){
				document.frmIchiran.elements["chkSentaku"][i].checked = false;
				document.frmIchiran.hidSentaku[i].value='';}
			}
		}else{
			if (<% = ubound(agstrTblData,2) + 1%>==1){
				document.frmIchiran.elements["chkDelTenpoSentaku"].checked = false;
				document.frmIchiran.elements["hidDelTenpoSentaku"].value='';
			}else{
				for (i=0; i<<% = ubound(agstrTblData,2) + 1%>; i++){
				document.frmIchiran.elements["chkDelTenpoSentaku"][i].checked = false;
				document.frmIchiran.hidDelTenpoSentaku[i].value='';}
			}
		}
	}
	asBtnDisable(0);
}

//-->
</script>

<body onunload="asWindowChk();">
	<form action="meisai2.asp" method="post" name="frmIchiran" target="fraMeisai2" onsubmit="return false">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="21px">
		<td width="130px" align="right" nowrap>
			<input type="hidden" name="txtHBunruiCd" value="<% = aplngHBunruiCd %>">
			<input type="hidden" name="txtHBunruiNm" value="<% = aplngHBunruiNm %>">
			<input type="hidden" name="rdoHbunruiKb" value="<% = aplngHBunruiKb %>">
			<input type="hidden" name="hidShiboriKb" value="<% = aplngShiboriKb %>">
			<input type="hidden" name="hidUpFlg" value="0">
			<input type="hidden" name="selKensu" value="<% = apintHyojiKensu %>">			
			<input type="hidden" name="hidKensakuHoukou" value="0">									
			<input type="hidden" name="hidRcdNumber" value="<%= apintRcdNum %>">
			<input type="hidden" name="hidUpdPhase" value="0">
			<input type="hidden" name="hidHattyubunruiDelTenpoFlg" value="<%=apintHattyubunruiDelTenpoFlg%>">
			<input type="button" value="全選択" style="HEIGHT: 25px; WIDTH: 60px" 
			onclick="zensentaku();" id="button1" name="button1">
			<input type="button" value="選択解除" style="HEIGHT: 25px; WIDTH: 60px" 
			onclick="zensentaku_off();" id="button2" name="button2"></td>
		<td width="400px" align="center">
			<table align="center" border="0" cellPadding="0" cellSpacing="0" width="100%">
			<tr height="21px">
				<td NOWRAP align="right" width="70px"><%=xButtonBack%></td>
				<td NOWRAP width="260px">
				<table align="center" border="1" cellPadding="1" cellSpacing="1" width="100%">
				<tr height="21px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="100%" border="1">
					<font color="white">件数：</font>
					<font color="white"><strong><% = aglngTotalData %></strong></font>
					<font color="white">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmIchiran.selPage.value,<%=ubound(agstrTblData,2)+1%>);">
					<%for xIdx=1 to (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)
						if xIdx = clng(apintRcdNum)/clng(apintHyojiKensu)+1 then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%></select>
					<font color="white"> / <% = (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu) %>ページ）
					</font></td></tr></table></td>
				<td NOWRAP align="left" width="70px"><%=xButtonNext%></td></tr>
			</table></td>
		<td width="130px" align="right" nowrap>
			<input type="button" name="btnUpd" value="更新" style="HEIGHT: 23px;width:50px" onclick="afUpdateMsg(<%=apintHyojiKensu%>);">
		</td></tr>
	</table>
		
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td noWrap width="80px" ALIGN="center"><font color="white">コード</font></td>
		<td noWrap width="300px" ALIGN="center"><font color="white">名称</font></td>
		<td noWrap width="210px" ALIGN="center"><font color="white">発注分類</font></td>
		<td noWrap width="70px" ALIGN="center"><font color="white">選択</font></td>
		<% if aplngHBunruiKb = 1 and apintHattyubunruiDelTenpoFlg = 1 then '店舗削除対象企業の場合%>
			<td noWrap width="70px" ALIGN="center"><font color="white">店舗削除</font></td>
		<% end if %>
<%	'件数分Loop
	for xIdx = 0 to ubound(agstrTblData,2)
		'条件設定
		if  ubound(agstrTblData,2)=0 then 
			xPhaseHtml=""
		else
			xPhaseHtml="[" & xIdx & "]"
		end if
%>
	<tr height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<td noWrap ALIGN="right"><% = agstrTblData(0,xIdx) %>
			<input type="hidden" name="hidTenGyoCd" value="<%= agstrTblData(0,xIdx) %>"></td>
		<td noWrap ALIGN="left"><% = cfSetSpace(agstrTblData(1,xIdx)) %></td>
		<td noWrap ALIGN="left"><% = cfSetSpace(agstrTblData(2,xIdx)) %></td>
		<td noWrap ALIGN="center">
			<input type="checkbox" name="chkSentaku" value="0"
			 onclick="frmIchiran.hidUpdPhase.value=1;
			 if (this.checked){frmIchiran.hidSentaku<%=xPhaseHtml%>.value='on'}
			 else{frmIchiran.hidSentaku<%=xPhaseHtml%>.value=''}">
			<input type="hidden" name="hidSentaku" value=""></td>
		<% if aplngHBunruiKb = 1 and apintHattyubunruiDelTenpoFlg = 1 then '店舗削除対象企業の場合%>
		<td noWrap ALIGN="center">
			<input type="checkbox" name="chkDelTenpoSentaku" value="0"
			<% if cfSetSpace(agstrTblData(3,xIdx)) = 1 then %>
				checked
			<% end if %>
			 onclick="frmIchiran.hidUpdPhase.value=1;
			 if (this.checked){frmIchiran.hidDelTenpoSentaku<%=xPhaseHtml%>.value='1'}
			 else{frmIchiran.hidDelTenpoSentaku<%=xPhaseHtml%>.value=''}">
			<% if cfSetSpace(agstrTblData(3,xIdx)) = 0 then %>
				<input type="hidden" name="hidDelTenpoSentaku" value="">
			<% else %>
				<input type="hidden" name="hidDelTenpoSentaku" value="1">
			<% end if %>
			</td>
		<% end if%>
	</tr>
<%	
	next
%>
	</table>
	</form>
	</body>
	</html>

<%
end sub
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/12/16 Ver 001 版数を001とする  by toho大森
'*  更新履歴　: Rev 12.7.23 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
Dim xUpdTenGyo		'仕入先
Dim xUpdCheck		'更新対象ﾁｪｯｸ
Dim xUpdDelTenpoCheck		'更新対象ﾁｪｯｸ(発注分類店舗削除)
Dim xIdx			'Index
Dim xTemp
Dim xSysDate
Dim xSql
Dim xCnt
Dim xLineCnt

Dim xValUpdTenGyo	'発注分類CD
Dim xValUpdCheck	'更新対象ﾁｪｯｸ
Dim xValUpdDelTenpoCheck	'更新対象ﾁｪｯｸ(発注分類店舗削除)
Dim apUpdFlg		'更新対象か判断

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next

	afUpdate=false
	
	'DB接続
	if Not cfConnectDatabase then exit function
	
	xSysDate=cfSetDateTime()

	xUpdTenGyo = Split(Request("hidTenGyoCd"),",")
	xUpdCheck = Split(Request("hidSentaku"),",")
	
	'発注分類削除店舗対象フラグ
	if aplngHBunruiKb = 1 then
		apintHattyubunruiDelTenpoFlg = Trim(request("hidHattyubunruiDelTenpoFlg"))
		if apintHattyubunruiDelTenpoFlg = 1 then
			xUpdDelTenpoCheck = Split(Request("hidDelTenpoSentaku"),",")
		end if
	else
		apintHattyubunruiDelTenpoFlg = 0
	end if
	
	objConn.BeginTrans
	xLineCnt=ubound(xUpdTenGyo)
	for xIdx=0 to xLineCnt
		
		if cint(xLineCnt)=0 then
			xValUpdTenGyo=Trim(Request("hidTenGyoCd"))
			xValUpdCheck=Trim(Request("hidSentaku"))
			'発注分類削除店舗対象判断
			if apintHattyubunruiDelTenpoFlg = 1 then
				xValUpdDelTenpoCheck=Trim(Request("hidDelTenpoSentaku"))
			end if
		else
			xValUpdTenGyo=Trim(xUpdTenGyo(xIdx))
			xValUpdCheck=Trim(xUpdCheck(xIdx))
			'発注分類削除店舗対象判断
			if apintHattyubunruiDelTenpoFlg = 1 then
				xValUpdDelTenpoCheck=Trim(xUpdDelTenpoCheck(xIdx))			
			end if
		end if

		if xValUpdCheck<>"" then
		'登録.更新
		
			xCnt=0
			
			if aplngHBunruiKb = "0" then	'業態発注分類
				xSql = "UPDATE M_業態発注分類 SET"
				xSql = xSql & " 発注分類名称='" & aplngHBunruiNm & "'"
				xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
				xSql = xSql & ",更新日付='" & xSysDate & "'"
				xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
				xSql = xSql & " AND 業態CD=" & xValUpdTenGyo
				xSql = xSql & " AND 発注分類CD=" & aplngHBunruiCd
				objConn.execute xSql,xCnt
				if err<>0 then
					objConn.RollbackTrans
					call csOutputLogTxt(Err.Number, "afUpdate(meisai2.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfc40")
					call asErrorHTML(SQL_NG)
					exit function
				else
					call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			
				if cint(xCnt)=0 then	
				'登録
					xSql = " INSERT INTO M_業態発注分類 ("
					xSql = xSql & " 企業CD,業態CD,発注分類CD,発注分類名称,"
					xSql = xSql & " 使用区分,ﾕｰｻﾞID,更新日付)"
					xSql = xSql & " VALUES "
					xSql = xSql & "(" & aplngKigyoCd & "," & xValUpdTenGyo
					xSql = xSql & "," & aplngHBunruiCd & ",'" & aplngHBunruiNm & "',0"
					xSql = xSql & ",'" & Session("LogonID") & "'"
					xSql = xSql & ",'" & xSysDate & "')"
					objConn.execute xSql,xCnt
					if err<>0 then
						objConn.RollbackTrans
						call csOutputLogTxt(Err.Number, "afUpdate(meisai2.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfc40")
						call asErrorHTML(SQL_NG)
						exit function
					else
						call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				end if	
			else
				xSql = "UPDATE M_発注分類 SET"
				xSql = xSql & " 発注分類名称='" & aplngHBunruiNm & "'"
				xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
				xSql = xSql & ",更新日付='" & xSysDate & "'"
				xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
				xSql = xSql & " AND 店舗CD=" & xValUpdTenGyo
				xSql = xSql & " AND 発注分類CD=" & aplngHBunruiCd
				objConn.execute xSql,xCnt
				if err<>0 then
					objConn.RollbackTrans
					call csOutputLogTxt(Err.Number, "afUpdate(meisai2.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfc40")
					call asErrorHTML(SQL_NG)
					exit function
				else
					call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			
				if cint(xCnt)=0 then	
				'登録
					xSql = " INSERT INTO M_発注分類 ("
					xSql = xSql & " 企業CD,店舗CD,発注分類CD,発注分類名称,"
					xSql = xSql & " 使用区分,ﾕｰｻﾞID,更新日付)"
					xSql = xSql & " VALUES "
					xSql = xSql & "(" & aplngKigyoCd & "," & xValUpdTenGyo
					xSql = xSql & "," & aplngHBunruiCd & ",'" & aplngHBunruiNm & "',0"
					xSql = xSql & ",'" & Session("LogonID") & "'"
					xSql = xSql & ",'" & xSysDate & "')"
					objConn.execute xSql,xCnt
					if err<>0 then
						objConn.RollbackTrans
						call csOutputLogTxt(Err.Number, "afUpdate(meisai2.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfc40")
						call asErrorHTML(SQL_NG)
						exit function
					else
						call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				end if	
			end if
		end if
		
		'発注分類削除店舗
		if apintHattyubunruiDelTenpoFlg = 1 then
			'発注分類削除店舗対象 削除
			xSql = "delete from M_発注分類店舗削除 "
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			xSql = xSql & " AND 店舗CD=" & xValUpdTenGyo
			xSql = xSql & " AND 発注分類CD=" & aplngHBunruiCd
			objConn.execute xSql,xCnt
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(Err.Number, "afUpdate(meisai2.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfc40")
				call asErrorHTML(SQL_NG)
				exit function
			else
				call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		
			'発注分類削除店舗対象 登録
			if xValUpdDelTenpoCheck<>"" then
			'登録
				xSql = " INSERT INTO M_発注分類店舗削除 ("
				xSql = xSql & " 企業CD,店舗CD,発注分類CD,ﾕｰｻﾞID,更新日付)"
				xSql = xSql & " VALUES "
				xSql = xSql & "(" & aplngKigyoCd & "," & xValUpdTenGyo
				xSql = xSql & "," & aplngHBunruiCd & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & xSysDate & "')"
				objConn.execute xSql,xCnt
				if err<>0 then
					objConn.RollbackTrans
					call csOutputLogTxt(Err.Number, "afUpdate(meisai2.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfc40")
					call asErrorHTML(SQL_NG)
					exit function
				else
					call csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			end if
		end if
	next
	
	objConn.CommitTrans

	'DB接続解除
	call cfCloseDatabase
	

	afUpdate=true
	
end function
%>


<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/12/16 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
	case SQL_DATA_NONE 
		xMsg = "検索データがありませんでした"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body> 
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
</html>
<%
end sub
%>
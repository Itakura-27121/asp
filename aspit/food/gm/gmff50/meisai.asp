<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面表示
'*  備考        :
'*  更新履歴    : 2008/07/07 Rev 8.7.2 新規作成  by M.Iiduka
'*              : 2009/03/26 Rev 9.3.26 Key違反になるﾊﾞｸﾞ対応　by 大庭
'*              : Rev 19.3.29 【保守対応】タイムアウト対応(LOOP JOIN) by tamura
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
	frmIchiran.hidKensakuHoukou.value=jFlg;
	if(frmIchiran.hidUpdPhase.value==1){
		if (confirm("編集されています、更新しますか？")){
			//2重クリック防止
			parent.fraCommand.afDisable();
			//更新して次のページへ
			if (afChkData(jCnt,1) == true){	//入力データチェック
				frmIchiran.hidUpFlg.value=1;
				frmIchiran.submit();
				return true;
			}else
				//2重クリック解除
				parent.fraCommand.afDisOffKensaku();
				parent.fraCommand.afDisOffKoushin();
				return false;}
		else{
			return false;}
	}
	//２重クリック防止
	parent.fraCommand.afDisable();
	frmIchiran.submit();
	return;

}

//入力データチェック
function afChkData(jCnt,xUpFlg)
{
	var jIdx;
	for(jIdx=0;jIdx<jCnt;jIdx++){
		if(afChkDataDetail(jCnt,jIdx,xUpFlg)== false){return false};
	}
	
	return true;
}

//入力データチェック詳細
function afChkDataDetail(xFlg,xIdx,xUpFlg){
	var xDammy;
	if (xFlg==1){
	//一行のみの場合
		if(frmIchiran.txtAfterRitsu.value!=""){
			xDammy = frmIchiran.txtAfterRitsu.value.replace(",", "");
			if (isNaN(xDammy)==false){
				//半角に変換
				if (csFuncToHankaku(frmIchiran.txtAfterRitsu)==false){
				    frmIchiran.txtAfterRitsu.value = "";
				    return false;
				}
				//999,999,999⇒999999999に変換
				frmIchiran.txtAfterRitsu.value=cfChgStrToNum(frmIchiran.txtAfterRitsu.value);
			}
			//数値チェック
			if (csFuncIsNumeric2(frmIchiran.txtAfterRitsu,6,3)== false){
			    frmIchiran.txtAfterRitsu.value = "";
			    return false
			};
			//マイナスチェック
			if (frmIchiran.txtAfterRitsu.value.charAt(0)=="-") {
				alert("0以上を入力して下さい");
				frmIchiran.txtAfterRitsu.value = "";
				frmIchiran.txtAfterRitsu.focus();
				return false;
			}
		}
		//必須チェック
		if (xUpFlg==1 || xUpFlg==2){
			if (frmIchiran.selAfterTanni.value=='NOSELECT' && frmIchiran.txtAfterRitsu.value!=""){
				alert("変換後単位を設定してください");
				frmIchiran.selAfterTanni.focus();
				return false;
			}
			if (frmIchiran.selAfterTanni.value!='NOSELECT' && frmIchiran.txtAfterRitsu.value==""){
				alert("変換倍率を設定してください");
				frmIchiran.txtAfterRitsu.value = "";
				frmIchiran.txtAfterRitsu.focus();
				return false;
			}
		}
	}else{
	//複数行の場合
		if(frmIchiran.txtAfterRitsu[xIdx].value!=""){
			xDammy = frmIchiran.txtAfterRitsu[xIdx].value.replace(",", "");
			if (isNaN(xDammy)==false){
				//半角に変換
				if (csFuncToHankaku(frmIchiran.txtAfterRitsu[xIdx])==false){
				    frmIchiran.txtAfterRitsu[xIdx].value = "";
				    return false;
				}
				//999,999,999⇒999999999に変換
				frmIchiran.txtAfterRitsu[xIdx].value=cfChgStrToNum(frmIchiran.txtAfterRitsu[xIdx].value);
			}
			//数値チェック
			if (csFuncIsNumeric2(frmIchiran.txtAfterRitsu[xIdx],6,3)== false){
			    frmIchiran.txtAfterRitsu[xIdx].value = "";
			    return false
			};
			//マイナスチェック
			if (frmIchiran.txtAfterRitsu[xIdx].value.charAt(0)=="-") {
				alert("0以上を入力して下さい");
				frmIchiran.txtAfterRitsu[xIdx].value = "";
				frmIchiran.txtAfterRitsu[xIdx].focus();
				return false;
			}
		}
		//必須チェック
		if (xUpFlg==1 || xUpFlg==2){
			if (frmIchiran.selAfterTanni[xIdx].value=='NOSELECT' && frmIchiran.txtAfterRitsu[xIdx].value!=""){
				alert("変換後単位を設定してください");
				frmIchiran.selAfterTanni[xIdx].focus();
				return false;
			}
			if (frmIchiran.selAfterTanni[xIdx].value!='NOSELECT' && frmIchiran.txtAfterRitsu[xIdx].value==""){
				alert("変換倍率を設定してください");
				frmIchiran.txtAfterRitsu[xIdx].value = "";
				frmIchiran.txtAfterRitsu[xIdx].focus();
				return false;
			}
		}
	}
}

//onblur時処理
function afOnBlur(xFlg,xIdx,xUpFlg)
{
	if(afChkDataDetail(xFlg,xIdx,xUpFlg)==false){return false};
	//フォーマット「変換倍数」
	afFormatRitsu(xFlg,xIdx);
}

//フォーマット変換処理[変換倍数]
function afFormatRitsu(xFlg,xIdx)
{
	if (xFlg==1){
	//一行のみの場合
		if(frmIchiran.elements['txtAfterRitsu'].value!=""){
			frmIchiran.elements['txtAfterRitsu'].value=cfChgNumToStr(frmIchiran.elements['txtAfterRitsu'].value);
		}
	}else{
	//複数行の場合
		if(frmIchiran.elements['txtAfterRitsu'][xIdx].value!=""){
			frmIchiran.elements['txtAfterRitsu'][xIdx].value=cfChgNumToStr(frmIchiran.elements['txtAfterRitsu'][xIdx].value);
		}
	}
	
	return true;
}

//一括設定
function afSetData(jCnt)
{
	var jIdx;
	
	//必須チェック
	if((frmIchiran.chkTanni.checked==false)&&(frmIchiran.chkRitsu.checked==false)){
		alert("一括設定項目にチェックして下さい");
		return false;
	}
	//【設定用変換倍率】チェック
	if(afChkSetRitsu()==false){return false};
	
	//一括設定
	if (jCnt==1){
		if(frmIchiran.chkTanni.checked==true){
			frmIchiran.selAfterTanni.value=frmIchiran.selSetTanni.value;
			frmIchiran.hidUpdPhase.value=1;
		}
		if(frmIchiran.chkRitsu.checked==true){
			frmIchiran.txtAfterRitsu.value=frmIchiran.txtSetRitsu.value;
			frmIchiran.hidUpdPhase.value=1;
		}
	}else{
		for(jIdx=0;jIdx<jCnt;jIdx++){
			if(frmIchiran.chkTanni.checked==true){
				frmIchiran.selAfterTanni[jIdx].value=frmIchiran.selSetTanni.value;
				frmIchiran.hidUpdPhase.value=1;
			}
			if(frmIchiran.chkRitsu.checked==true){
				frmIchiran.txtAfterRitsu[jIdx].value=frmIchiran.txtSetRitsu.value;
				frmIchiran.hidUpdPhase.value=1;
			}
		}
	}
}

//【設定用変換倍率】チェック
function afChkSetRitsu(){
	var xDammy;
	if(frmIchiran.txtSetRitsu.value!=""){
		xDammy = frmIchiran.txtSetRitsu.value.replace(",", "");
		if (isNaN(xDammy)==false){
			//半角に変換
			if (csFuncToHankaku(frmIchiran.txtSetRitsu)==false) {
			    frmIchiran.txtSetRitsu.value = "";
			    return false;
			}
			//999,999,999⇒999999999に変換
			frmIchiran.txtSetRitsu.value=cfChgStrToNum(frmIchiran.txtSetRitsu.value);
		}
		//数値チェック
		if (csFuncIsNumeric2(frmIchiran.txtSetRitsu,6,3)== false){
		    frmIchiran.txtSetRitsu.value = "";
		    return false
		};
		//マイナスチェック
		if (frmIchiran.txtSetRitsu.value.charAt(0)=="-") {
			alert("0以上を入力して下さい");
			frmIchiran.txtSetRitsu.value = "";
			frmIchiran.txtSetRitsu.focus();
			return false;
		}
		//フォーマット
		frmIchiran.txtSetRitsu.value=cfChgNumToStr(frmIchiran.txtSetRitsu.value);
	}
	return true;
}

//項目説明ﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを開く
var popHelp;
function ajPop()
{
var url
var option

	ajWindowChk();
	
	url = 'pop.asp?'

	option = 'width=450,height=100,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)
}

//項目説明ﾎﾟｯﾌﾟｳｲﾝﾄﾞｳを閉じる
function ajWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

<%
	call csFuncIsNumeric2
	call csFuncToHankaku
	call csFuncChkDate()
%>
//-->
</script>
<%
	'JavaScript関数呼び出し
	call cfFormatNumber
%>
</head>
<%

Dim apintRcdNum				'レコードナンバー
Dim agstrTblData()			'検索結果データ
Dim agblnResultFlg			'検索結果フラグ
	
Dim aplngKigyoCd			'引継企業CD
Dim aplngShiiresaki			'引継仕入先CD
Dim aplngDBunrui            '引継大分類コード
Dim aplngTBunrui            '引継中分類コード
Dim apstrShokuzaiCdFrom     '引継企業食材コードFrom
Dim apstrShokuzaiCdTo       '引継企業食材コードTo
Dim apstrShokuzaiNm         '引継企業食材名称
Dim aplngTanni              '引継単位
Dim apintSettei	            '引継検索条件
	
Dim aglngTotalData			'検索データ総数
Dim apintHyojiKensu			'明細部に表示件数
Dim apstrTanniData()		'単位マスタデータ
Dim aplngTanniCnt			'単位データ総数
Const CON_DEBUG=""

	'メイン
	call Main
	'DB接続解除
	call cfCloseDatabase
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisai.asp)" & err.Description, "Error","gmff50")
		exit sub
	end if
	
	'企業CD
	aplngKigyoCd = Session("Wk_ComCD")
	'表示件数				
	apintHyojiKensu = Request("selKensu")
	'検索開始レコード位置設定
	apintRcdNum = clng(Request("hidRcdNumber"))
	'仕入先コード
	aplngShiiresaki = Request("selShiireList")
	'大分類コード
	aplngDBunrui = Request("selDBunruiList")	
	'中分類コード
	aplngTBunrui = Request("selTBunruiList")	
	'企業食材コードFrom
	apstrShokuzaiCdFrom = Request("txtShokuzaiCdFrom")
	'企業食材コードTo
	apstrShokuzaiCdTo = Request("txtShokuzaiCdTo")	
	'企業食材名称
	apstrShokuzaiNm = Request("txtShokuzaiNm")	
	'単位
	aplngTanni = Request("selTanniList")
	'検索条件
	apintSettei =  Request("radSettei")
	
	select case Request("hidUpFlg")
	'前／次ページボタン押下時（更新あり）	
	case "1"
		'①データ更新
		if Not(afUpdate) then exit sub
		'単位マスタを検索し、データを配列に格納
		if afSelect_TanniM() = false then exit sub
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
		'単位マスタを検索し、データを配列に格納
		if afSelect_TanniM() = false then exit sub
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
'*  更新履歴  : 2008/07/07 Rev 8.7.2 新規作成  by M.Iiduka
'*            : Rev 19.3.29 【保守対応】タイムアウト対応(LOOP JOIN) by tamura
'************************************************************************

	'SQL文作成
	xStr = "SELECT M_食材.企業食材CD"
	xStr = xStr & ",M_食材.企業食材名称"
	xStr = xStr & ",M_食材.仕入先CD"
	xStr = xStr & ",ISNULL(M_仕入先.仕入先略称,'')"
	xStr = xStr & ",M_食材.配送部門CD"
	xStr = xStr & ",M_店舗.店舗名称"
	xStr = xStr & ",ISNULL(M_仕入先.仕入先略称,'')"
	xStr = xStr & ",M_食材.業者食材CD"
	xStr = xStr & ",M_食材.業者食材名称"
	xStr = xStr & ",M_食材.単価単位"
	xStr = xStr & ",M_単位.単位名称"
	xStr = xStr & ",M_棚卸単位変換.変換後単価単位"
	xStr = xStr & ",M_棚卸単位変換.変換倍率"
	xStr = xStr & " FROM ("
	xStr = xStr & " SELECT 企業CD,企業食材CD,企業食材名称,仕入先CD,配送部門CD,業者食材CD,業者食材名称"
	xStr = xStr & "       ,CASE WHEN 配送部門CD>0 THEN 本部在庫単位 ELSE 単価単位 END AS 単価単位,大分類CD,中分類CD"
	xStr = xStr & " FROM VM_企業店舗食材 WHERE 半製品区分=0 "
	xStr = xStr & " GROUP BY 企業CD,企業食材CD,企業食材名称,仕入先CD,配送部門CD,業者食材CD,業者食材名称,CASE WHEN 配送部門CD>0 THEN 本部在庫単位 ELSE 単価単位 END,大分類CD,中分類CD"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT 企業CD,企業食材CD,企業食材名称,新仕入先CD AS 仕入先CD,配送部門CD,新業者食材CD AS 業者食材CD,新業者食材名称 AS 業者食材名称"
	xStr = xStr & "       ,CASE WHEN 配送部門CD>0 THEN 本部在庫単位 ELSE 新単価単位 END AS 単価単位,大分類CD,中分類CD"
	xStr = xStr & " FROM VM_企業店舗食材 WHERE 半製品区分=0 AND 新仕入先開始日 <> '9999/99/99' AND 新仕入先CD IS NOT NULL"
	xStr = xStr & " GROUP BY 企業CD,企業食材CD,企業食材名称,新仕入先CD,配送部門CD,新業者食材CD,新業者食材名称"
	xStr = xStr & "         ,CASE WHEN 配送部門CD>0 THEN 本部在庫単位 ELSE 新単価単位 END,大分類CD,中分類CD"
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT 企業CD,企業食材CD,企業食材名称,0 AS 仕入先CD,0 AS 配送部門CD,'' AS 業者食材CD,'' AS 業者食材名称,本部在庫単位 AS 単価単位,大分類CD,中分類CD"
	xStr = xStr & " FROM VM_企業店舗食材 WHERE 半製品区分=1 "
	xStr = xStr & " GROUP BY 企業CD,企業食材CD,企業食材名称,本部在庫単位,大分類CD,中分類CD) M_食材"
	xStr = xStr & " LEFT JOIN M_仕入先 ON M_食材.仕入先CD = M_仕入先.仕入先CD"
	xStr = xStr & " LEFT JOIN M_店舗 ON M_食材.企業CD = M_店舗.企業CD AND M_食材.配送部門CD = M_店舗.店舗CD"
	xStr = xStr & " LEFT JOIN M_単位 ON M_食材.単価単位 = M_単位.単位CD"
	xStr = xStr & " LEFT LOOP JOIN M_棚卸単位変換 ON M_食材.企業CD = M_棚卸単位変換.企業CD"
	xStr = xStr & "  AND M_食材.企業食材CD = M_棚卸単位変換.企業食材CD"
	xStr = xStr & "  AND M_食材.仕入先CD = M_棚卸単位変換.仕入先CD"
	xStr = xStr & "  AND M_食材.業者食材CD = M_棚卸単位変換.業者食材CD"
	xStr = xStr & "  AND M_食材.単価単位 = M_棚卸単位変換.単価単位"	
	xStr = xStr & " WHERE M_食材.企業CD = " & aplngKigyoCd
	xStr = xStr & " AND M_食材.仕入先CD IS NOT NULL"
	'仕入先名
	if aplngShiiresaki <> "NOSELECT" then
		xStr = xStr & " AND M_食材.仕入先CD = " & aplngShiiresaki
	end if
	'大分類
	if aplngDBunrui <> "NOSELECT" then
		xStr = xStr & " AND M_食材.大分類CD = " & aplngDBunrui
	end if
	'中分類
	if aplngTBunrui <> "NOSELECT" then
		xStr = xStr & " AND M_食材.中分類CD = " & aplngTBunrui
	end if
	'企業食材コードFrom
	if apstrShokuzaiCdFrom <> "" then
		xStr = xStr & " AND M_食材.企業食材CD>='" & apstrShokuzaiCdFrom & "'"
	end if
	'企業食材コードTo
	if apstrShokuzaiCdTo <> "" then
		xStr = xStr & " AND M_食材.企業食材CD<='" & apstrShokuzaiCdTo & "'"
	end if
	'企業食材名称
	if apstrShokuzaiNm <> "" then
		xStr = xStr & " AND M_食材.企業食材名称 Like '%" & apstrShokuzaiNm & "%'"
	end if
	'単位
	if aplngTanni <> "NOSELECT" then
		xStr = xStr & " AND M_食材.単価単位 = " & aplngTanni
	end if
	'検索条件
	select case apintSettei
	case "0"
		xStr = xStr & " AND ISNULL(M_棚卸単位変換.変換後単価単位,99999) = 99999"
	case "1"
		xStr = xStr & " AND ISNULL(M_棚卸単位変換.変換後単価単位,99999) <> 99999"
	end select
	'[表示順]
	xStr = xStr & " ORDER BY M_食材.企業食材CD,M_食材.仕入先CD,M_食材.配送部門CD,M_食材.業者食材CD"
	

	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),apintHyojiKensu,apintRcdNum,aglngTotalData,agstrTblData,false)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")
		exit sub
	case else
	'HTML文作成
		call asEditHTML
	end select	
	
End sub
%>

<%
function afSelect_TanniM()
'************************************************************************
'*  関数名　　: Sub afSelect_TanniM() 
'*  版数　　　: 001
'*  機能概要　: 単位マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/07/02 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************

	afSelect_TanniM = false

	'HTML作成		
	xStr = "SELECT 単位CD,単位名称 FROM M_単位 "
	xStr = xStr & " ORDER BY 単位CD"

	'検索データの取得
	select case cfMkArraySearchData(xStr,aplngTanniCnt,apstrTanniData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_TanniM(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afSelect_TanniM = true
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2008/07/07 Rev 8.7.2 新規作成  by M.Iiduka
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xShiireName     '仕入先or配送部門名

	'改ページボタン表示判別
	select case agblnResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	end select

Dim xShowSet    '反映の表示
Dim xLeftTop   '<div id="Layer_Left">のtop
Dim xRightTop   '<div id="Layer_Right">のtop
    If Request("selTanniList") <> "NOSELECT" Then
        xShowSet = True
        xLeftTop = "60px"
        xRightTop = "55px"
    Else
        xShowSet = False
        xLeftTop = "5px"
        xRightTop = "0px"
    End If
'HTML作成
%>
<script language="JavaScript">
<!--

function MovePage(xNum)
{
var xNumber;
	xNumber=frmIchiran.hidRcdNumber.value;
	frmIchiran.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
	if(afNextUpdateMsg(1, <%=ubound(agstrTblData,2)+1%>)==false){
		frmIchiran.selPage.value=frmIchiran.hidOldKensu.value;
		frmIchiran.hidRcdNumber.value=xNumber;
		return true;
	}
	parent.fraCommand.afDisable();
}

//onload時処理
function afOnLoad(jCnt)
{
	var jIdx;
	if (jCnt==1){
	//一行のみの場合
		//フォーマット「変換倍数」
		afFormatRitsu(jCnt,0);
	}else{
	//複数行の場合
		for(jIdx=0;jIdx<jCnt;jIdx++){
			//フォーマット「変換倍数」
			afFormatRitsu(jCnt,jIdx);
		}	
	}
	
	return true;
}

//-->
</script>

<body onload="afOnLoad(<%=ubound(agstrTblData,2)+1%>);frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;" onunload="ajWindowChk();">
    <form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
    <% If xShowSet Then %>
    <table id="idSetTable" WIDTH="280px" ALIGN="right" BORDER="1" CELLSPACING="1" CELLPADDING="0"
     bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
     bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
     bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
     style="position: fixed; top: 5px; right: 5px;">
    <tr height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
        <td noWrap width="95px"  ALIGN="center">
            <input type="checkbox" name="chkTanni">
            <font color="white">棚卸単位</font>
        </td>
        <td noWrap width="85px"  ALIGN="center">
            <input type="checkbox" name="chkRitsu">
            <font color="white">変換倍率</font>
        </td>
        <td noWrap width="100px" ALIGN="center"><font color="white">表示分一括設定</font></td>
    </tr>
    <tr height="25px" bgcolor=<% = MASTER_TABLE_FIELD %>>
        <td noWrap ALIGN="left"><!--単位-->
            <select id="selSetTanni" name="selSetTanni" style="width:100%">
            <%call csMakeList(apstrTanniData,0,1,null,true,aplngTanniCnt)%>
            </select>
        </td>
        <td noWrap ALIGN="left"><!--倍率-->
            <INPUT type="text" name="txtSetRitsu" style="width:83px; text-align:right" maxlength="11"
             onblur="afChkSetRitsu();">
        </td>
        <td noWrap ALIGN="center"><!--反映-->
            <INPUT type="button" name="btnSet" value="反映" style="height: 23px; width: 80px"
             onclick="afSetData(<%=ubound(agstrTblData,2)+1%>);">
        </td>
    </tr>
    </table>
    <% End If %>
    <table width=100% height="<%=(ubound(agstrTblData,2) + 1) * 25 + (ubound(agstrTblData,2) + 1) + 85%>px" align="center">
    <tr width="*" height="*">
        <td>
            <div id="Layer_Left" style="position:absolute; width:662px; height:auto; z-index:1; left: 5px; top: <%=xLeftTop%>;">
                <table width=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
                <tr height="21px">
                    <td width="290px" align="left" nowrap>
                        &nbsp;&nbsp;<a href="javascript:ajPop();"><font color="red">項目説明はここをクリック</font></a>
                        <INPUT type="hidden" name="selShiireList" value="<% = aplngShiiresaki %>">
                        <INPUT type="hidden" name="selDBunruiList" value="<% = aplngDBunrui %>">
                        <INPUT type="hidden" name="selTBunruiList" value="<% = aplngTBunrui %>">
                        <INPUT type="hidden" name="txtShokuzaiCdFrom" value="<% = apstrShokuzaiCdFrom %>">
                        <INPUT type="hidden" name="txtShokuzaiCdTo" value="<% = apstrShokuzaiCdTo %>">
                        <INPUT type="hidden" name="txtShokuzaiNm" value="<% = apstrShokuzaiNm %>">
                        <INPUT type="hidden" name="selTanniList" value="<% = aplngTanni %>">
                        <INPUT type="hidden" name="radSettei" value="<% = Request("radSettei") %>">
                        <INPUT type="hidden" name="hidUpFlg" value="0">
                        <INPUT type="hidden" name="selKensu" value="<% = apintHyojiKensu %>">
                        <INPUT type="hidden" name="hidKensakuHoukou">
                        <INPUT type="hidden" name="hidRcdNumber" value="<%= apintRcdNum %>">
                        <INPUT type="hidden" name="hidDispKensu" value="<%=ubound(agstrTblData,2)+1%>">
                        <INPUT type="hidden" name="hidUpdPhase" value="0">
                    </td>
                    <td width="430px" align="center">
                        <table align="center" border="0" cellPadding="0" cellSpacing="0" width="100%" height="27px;">
                        <tr height="21px">
                            <td NOWRAP align="right" width="80px"><%=xButtonBack%></td>
                            <td NOWRAP width="260px">
                                <table align="center" border="1" cellPadding="1" cellSpacing="1" width="100%">
                                <tr height="21px">
                                    <td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="100%" border="1">
                                        <font color="white">件数：</font>
                                        <font color="white"><strong><% = aglngTotalData %></strong></font>
                                        <font color="white">件（</font>
                                        <select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value,<%=ubound(agstrTblData,2)+1%>);">
                                        <%for xIdx=1 to (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)
                                            if xIdx = clng(apintRcdNum)/clng(apintHyojiKensu)+1 then
                                                %><option value="<%=xIdx%>" selected><%=xIdx%></option><%
                                            else
                                                %><option value="<%=xIdx%>"><%=xIdx%></option><%
                                            end if
                                        next%>
                                        </select>
                                        <font color="white"> / <% = (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu) %>ページ）</font>
                                    </td>
                                </tr>
                                </table>
                                <input type="hidden" name="hidOldKensu">
                            </td>
                            <td NOWRAP align="left" width="80px"><%=xButtonNext%></td>
                        </tr>
                        </table>
                    </td>
                    <td></td>
                </tr>
                </table>
                <table WIDTH="656px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0"
                 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
                 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
                 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
                <tr height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
                    <td noWrap width="100px" ALIGN="center"><font color="white">企業食材コード</font></td>
                    <td noWrap width="328px" ALIGN="center"><font color="white">食材名</font></td>
                    <td noWrap width="60px"  ALIGN="center"><font color="white">単位</font></td>
                    <td noWrap width="72px"  ALIGN="center"><font color="white">棚卸単位</font></td>
                    <td noWrap width="80px"  ALIGN="center"><font color="white">変換倍率</font></td>
                </tr>
<%	'件数分Loop
	for xIdx = 0 to ubound(agstrTblData,2)
%>
                <tr height="25px" bgcolor=<% = MASTER_TABLE_FIELD %>>
                    <td noWrap ALIGN="left"><!--企業食材コード-->
                        <% = cfSetSpace(agstrTblData(0,xIdx)) %>
                        <INPUT type="hidden" name="hidKShokuzaiCd" value="<% = agstrTblData(0,xIdx) %>">
                    </td>
                    <td noWrap ALIGN="left"><!--食材名-->
                        <% = cfSetSpace(agstrTblData(1,xIdx)) %>
                    </td>
                    <td noWrap ALIGN="left"><!--単位-->
                        <% = cfSetSpace(agstrTblData(10,xIdx)) %>
                        <INPUT type="hidden" name="hidTanni" value="<% = agstrTblData(9,xIdx) %>">
                    </td>
                    <td noWrap ALIGN="left"><!--変換後単位-->
                        <select id="selAfterTanni" name="selAfterTanni" style="width:100%" onchange="frmIchiran.hidUpdPhase.value=1;">
                        <%call csMakeList(apstrTanniData,0,1,agstrTblData(11,xIdx),true,aplngTanniCnt)%>
                        </select>
                    </td>
                    <td noWrap ALIGN="left"><!--変換倍率-->
                        <INPUT type="text" name="txtAfterRitsu" value="<% = agstrTblData(12,xIdx) %>" style="width:78px; text-align:right" maxlength="11"
                          onchange="frmIchiran.hidUpdPhase.value=1;"
                          onblur="afOnBlur(<%=ubound(agstrTblData,2)+1%>,<%=xIdx%>,'<%=Request("hidUpFlg")%>');">
                    </td>
                </tr>
<%	
	next
%>
                </table>
            </div>
        </td>
        <td>
            <div id="Layer_Right" style="position:absolute; width:calc(100% - 666px); height:auto; overflow: auto;z-index:1; left: 666px; top: <%= xRightTop %>;">
                <table BORDER="1" CELLSPACING="1" CELLPADDING="0"
                 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
                 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
                 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"
                 style="margin-top: 32px;">
                <tr height="25px" bgcolor="<% = MASTER_TABLE_TITLE %>">
                    <td noWrap width="100px" ALIGN="center"><font color="white">業者食材コード</font></td>
                    <td noWrap width="250px" ALIGN="center"><font color="white">業者食材名称</font></td>
                    <td noWrap width="250px" ALIGN="center"><font color="white">仕入先名</font></td>
                </tr>
<%	'件数分Loop
	for xIdx = 0 to ubound(agstrTblData,2)
		if agstrTblData(4,xIdx) = "0" then
			xShiireName = agstrTblData(3,xIdx)
		else
			xShiireName = "(配送)" & agstrTblData(5,xIdx)
		end if
%>
                <tr height="25px" bgcolor=<% = MASTER_TABLE_FIELD %>>
                    <td noWrap ALIGN="left"><!--業者食材コード-->
                        <% = cfSetSpace(agstrTblData(7,xIdx)) %>
                        <INPUT type="hidden" name="hidGShokuzaiCd" value="<% = agstrTblData(7,xIdx) %>">
                    </td>
                    <td noWrap ALIGN="left"><!--業者食材名称-->
                        <% = cfSetSpace(agstrTblData(8,xIdx)) %>
                    </td>
                    <td noWrap ALIGN="left"><!--仕入先名-->
                        <% = cfSetSpace(xShiireName) %>
                        <INPUT type="hidden" name="hidShiiresakiCd" value="<% = agstrTblData(2,xIdx) %>">
                        <INPUT type="hidden" name="hidHaisouCd" value="<% = agstrTblData(4,xIdx) %>">
                    </td>
                </tr>
<%	
	next
%>
                </table>
            </div>
        </td>
    </tr>
    </table>

</form>
</body>
<script language="JavaScript">
<!--
	parent.fraCommand.afDisOffKensaku();
	parent.fraCommand.afDisOffKoushin();
//-->
</script>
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
'*  更新履歴  : 2008/07/08 Rev 8.7.2 新規作成  by M.Iiduka
'*  更新履歴  : 2009/03/26 Rev 9.3.26 Deleteの条件修正（Key違反になるﾊﾞｸﾞ対応）by 大庭
'************************************************************************
Dim xIdx			'Index
Dim xTemp
Dim xSysDate
Dim xLineCnt

Dim xUpdShiiresakiCd	'仕入先CD
Dim xUpdHaisouCd    	'配送部門CD
Dim xUpdKShokuzaiCd	    '企業食材CD
Dim xUpdGShokuzaiCd	    '業者食材CD
Dim xUpdTanni	        '単価単位
Dim xUpdAfterTanni	    '変換後単価単位
Dim xUpdRitsu	        '変換倍数

Dim xValUpdShiiresakiCd	'仕入先CD
Dim xValUpdHaisouCd	    '配送部門CD
Dim xValUpdKShokuzaiCd	'企業食材CD
Dim xValUpdGShokuzaiCd	'業者食材CD
Dim xValUpdTanni	    '単価単位
Dim xValUpdAfterTanni	'変換後単価単位
Dim xValUpdRitsu	    '変換倍数

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afUpdate=false
	
	xSysDate = cfSetDateTime()

	xUpdShiiresakiCd = Split(Request("hidShiiresakiCd"),",")
	xUpdHaisouCd = Split(Request("hidHaisouCd"),",")
	xUpdKShokuzaiCd = Split(Request("hidKShokuzaiCd"),",")
	xUpdGShokuzaiCd = Split(Request("hidGShokuzaiCd"),",")
	xUpdTanni = Split(Request("hidTanni"),",")
	xUpdAfterTanni = Split(Request("selAfterTanni"),",")
	xUpdRitsu = Split(Request("txtAfterRitsu"),",")
	
	objConn.BeginTrans
	xLineCnt=ubound(xUpdShiiresakiCd)
	for xIdx=0 to xLineCnt
	
		if cint(xLineCnt)=0 then
			xValUpdShiiresakiCd=Trim(Request("hidShiiresakiCd"))
			xValUpdHaisouCd=Trim(Request("hidHaisouCd"))
			xValUpdKShokuzaiCd=Trim(Request("hidKShokuzaiCd"))
			xValUpdGShokuzaiCd=Trim(Request("hidGShokuzaiCd"))
			xValUpdTanni=Trim(Request("hidTanni"))
			xValUpdAfterTanni=Trim(Request("selAfterTanni"))
			xValUpdRitsu=Trim(Request("txtAfterRitsu"))		
		else
			xValUpdShiiresakiCd=Trim(xUpdShiiresakiCd(xIdx))
			xValUpdHaisouCd=Trim(xUpdHaisouCd(xIdx))
			xValUpdKShokuzaiCd=Trim(xUpdKShokuzaiCd(xIdx))
			xValUpdGShokuzaiCd=Trim(xUpdGShokuzaiCd(xIdx))
			xValUpdTanni=Trim(xUpdTanni(xIdx))
			xValUpdAfterTanni=Trim(xUpdAfterTanni(xIdx))
			xValUpdRitsu=Trim(xUpdRitsu(xIdx))
    	end if
		
		'【DELETE】
		xStr = "DELETE FROM M_棚卸単位変換 "
		xStr = xStr & " WHERE 企業CD=" & aplngKigyoCd
		xStr = xStr & " AND 企業食材CD='" & xValUpdKShokuzaiCd & "'"
		xStr = xStr & " AND 仕入先CD=" & xValUpdShiiresakiCd
		xStr = xStr & " AND 配送部門CD=" & xValUpdHaisouCd
		xStr = xStr & " AND 業者食材CD='" & xValUpdGShokuzaiCd & "'"
		'xStr = xStr & " AND 単価単位=" & xValUpdTanni

		objConn.execute xStr
					
		if err<>0 then
			call csOutputLogTxt(err.number, "afSelect_TanniM(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")
			call csInsLog(0,xStr,0,err.number,err.Description,false)
			asErrorHTML(SQL_NG)
			objConn.RollbackTrans 'ロールバック
			exit function
		else
			call csInsLog(0,xStr,1,err.number,err.Description,false)
		end if
		
		'【INSERT】
		if xValUpdAfterTanni <> "NOSELECT" then
			xStr = "insert into M_棚卸単位変換 ("
			xStr = xStr & "企業CD,企業食材CD,仕入先CD,配送部門CD,業者食材CD,単価単位,変換後単価単位,変換倍率,ﾕｰｻﾞID,更新日付"
			xStr = xStr & ") values ("
			xStr = xStr & aplngKigyoCd & ",'" & xValUpdKShokuzaiCd & "'," & xValUpdShiiresakiCd & ","
			xStr = xStr & xValUpdHaisouCd & ",'" & xValUpdGShokuzaiCd & "',"
			xStr = xStr & xValUpdTanni & "," & xValUpdAfterTanni & "," & xValUpdRitsu & ","
			xStr = xStr & "'" & Session("LogonID") & "','" & xSysDate  & "')"
		
			objConn.execute xStr
						
			if err<>0 then
				call csOutputLogTxt(err.number, "afSelect_TanniM(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff50")
				call csInsLog(0,xStr,0,err.number,err.Description,false)
				asErrorHTML(SQL_NG)
				objConn.RollbackTrans 'ロールバック
				exit function
			else
				call csInsLog(0,xStr,1,err.number,err.Description,false)
			end if
		end if			
	next
	
	objConn.CommitTrans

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
'*  更新履歴  : 2008/07/07 Rev 8.7.2 新規作成  by M.Iiduka
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
	case SQL_DATA_NONE 
		xMsg = "検索データはありませんでした"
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
<script language="JavaScript">
<!--
	parent.fraCommand.afDisOffKensaku();
//-->
</script>
</html>
<%
end sub
%>
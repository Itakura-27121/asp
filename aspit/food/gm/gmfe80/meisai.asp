<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</HEAD>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : メニューマスタの明細表示
'*  備考        :
'*  更新履歴    : 2007/10/01 Ver 7.10.1 新規作成  by Iiduka
'*              : 2008/07/25 Ver 8.7.25 予約日に設定がない場合、'0000/00/00'で登録  by M.Iiduka
'*              : 2008/08/08 Ver 8.8.8  M_ﾒﾆｭｰ.予約日,新予約日には「開始日/予約日」を登録  by M.Iiduka
'*              : 2009/06/01 Ver 9.6.1  予約日＜開始日、予約日>終了日チェック追加  by 土井
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'*              : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
Const NAME_MAXLENGTH = "40"		

	Dim agintIndx 			'カウンタ
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim agintMsgFlg         'メッセージフラグ

	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintGyotaiCd			'業態CD
	Dim agintMenuCd				'ﾒﾆｭｰCD
	Dim agstrMenuNm				'ﾒﾆｭｰ名称
	Dim agstrKanaNm				'ｶﾅ名称
	Dim agstrStaDate			'開始日
	Dim agstrEndDate			'終了日
	Dim agstrShouhin			'商品情報
	Dim agstrButtonColor		'ボタンカラー
	Dim agstrYoyakuDate			'予約日
	Dim agstrCopyData           '複写時送信データ
	Dim agstrMenuData()	        '検索結果データ
	Dim agintMenuCnt		    '検索データ総数
	Dim agstrGyotaiResult       '業態データ検索結果
	Dim agstrGyotai()		    '業態データ
	Dim agintGyotaiCnt			'業態データ総数
	Dim agstrMenuBumonResult    'ﾒﾆｭｰ部門データ検索結果
	Dim agstrMenuBumon()        'ﾒﾆｭｰ部門データ
	Dim agintMenuBumonCnt       'ﾒﾆｭｰ部門データ総数
	Dim agstrMenuKousei()       'ﾒﾆｭｰ構成データ
	Dim agintMenuKouseiCnt      'ﾒﾆｭｰ構成データ総数
	Dim agstrMishiyoMenu()      '未使用ﾒﾆｭｰ編集用データ
	Dim agintMishiyoMenuCnt     '未使用ﾒﾆｭｰ編集用データ総数
	Dim agstrMishiyoData        '未使用ﾒﾆｭｰデータ(CD)
	Dim agstrMishiyoNm          '未使用ﾒﾆｭｰデータ(名称)
	Dim agintMishiyoDataCnt     '未使用ﾒﾆｭｰデータ総数
	Dim agintGroupCd            'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	Dim agintBumonCd            'ﾒﾆｭｰ部門CD
	Dim agstrBumonDisable       'ﾒﾆｭｰ部門disabled制御
	Dim agstrNewTaxStartDate	'新消費税率区分開始日
	Dim aglngTaxKubun			'消費税率区分
	Dim aglngNewTaxKubun		'新消費税率区分   
    
    '[M_ﾒﾆｭｰ詳細]
    Const P_CON_COL_MENU_INFO_MENU_GROUP_CODE    = 0   'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
    Const P_CON_COL_MENU_INFO_MENU_BUMON_CODE    = 1   'ﾒﾆｭｰ部門CD
    Const P_CON_COL_MENU_INFO_MENU_NAME          = 2   'ﾒﾆｭｰ名称
    Const P_CON_COL_MENU_INFO_KANA_NAME          = 3   'ｶﾅ名称
    Const P_CON_COL_MENU_INFO_START_DATE         = 4   '開始日
    Const P_CON_COL_MENU_INFO_FINISH_DATE        = 5   '終了日
    Const P_CON_COL_MENU_INFO_PRODUCT_INFO       = 6   '商品情報
    Const P_CON_COL_MENU_INFO_BUTTON_COLOR       = 7   'ボタンカラー
    Const P_CON_COL_MENU_INFO_RESERVE_DATE       = 8   '予約日
    Const P_CON_COL_MENU_INFO_NEW_TAX_START_DATE = 9   '新消費税率区分開始日
    Const P_CON_COL_MENU_INFO_TAX_KUBUN          = 10  '消費税率区分
    Const P_CON_COL_MENU_INFO_NEW_TAX_KUBUN      = 11  '新消費税率区分

	'メイン
	call asMain
	'データベース接続解除
	call cfCloseDatabase
	
sub asMain()
	
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")				'企業コード
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	aglngKigyoCd = Session("wk_ComCD")				'企業コード
	agintGyotaiCd = Request("hidGyotaiCd")			'業態CD
	agintBumonCd = Request("hidBumonCd")            'ﾒﾆｭｰ部門CD
	agintGroupCd = Request("hidGroupCd")            'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	agintMenuCd = Request("hidMenuCd")				'ﾒﾆｭｰCD
	agstrMenuNm = Request("hidMenuNm")				'ﾒﾆｭｰ名称
	agstrKanaNm = Request("hidMenuKana")			'ｶﾅ名称
	if Request("hidStartYear") <> "" then           '開始日
		agstrStaDate = Request("hidStartYear") & "/" & Request("hidStartMonth") & "/" & Request("hidStartDay")
	else
		agstrStaDate = ""
	end if
	if Request("hidEndYear") <> "" then           '終了日
		agstrEndDate = Request("hidEndYear") & "/" & Request("hidEndMonth") & "/" & Request("hidEndDay")
	else
		agstrEndDate = ""
	end if
	agstrShouhin = Request("hidItemData")           '商品情報
	agstrButtonColor = Request("hidButtonColor")    'ボタンカラー
	if Request("hidYoyakuYear") <> "" then           '予約日
		agstrYoyakuDate = Request("hidYoyakuYear") & "/" & Request("hidYoyakuMonth") & "/" & Request("hidYoyakuDay")
	else
		agstrYoyakuDate = ""
	end if

	if Request("hidNewTaxStartDateYear") <> "" then     '新消費税率区分開始日
		agstrNewTaxStartDate = Request("hidNewTaxStartDateYear") & "/" & Request("hidNewTaxStartDateMonth") & "/" & Request("hidNewTaxStartDateDay")
	else
		agstrStaDate = ""
	end if
	aglngTaxKubun = Request("hidTaxKubun")			        '消費税率区分
	aglngNewTaxKubun = Request("hidNewTaxKubun")			'新消費税率区分
	
	'フェイズ設定
	agintPhase = Request("hidPhase")

	select Case agintPhase
	Case 0,1
	'明細表示,更新キャンセル時表示	
		call asGetMeisai
	Case 2,3,4
	'新規登録/登録キャンセル・エラーからの戻り時(新規)/複写時
		call asShinkiHTML
	Case 6
	'エラー
		call asDisplayMsg(Request("hidMsgNo"))
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名      : asHTML_HEADDER
'*  機能概要    : HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//コピー機能
function asCopy(xCount){
var xIdx;
var xColspan;
var xColumn;
var xColumnNew;
	var ifra_Kousei = document.getElementById("ifra_Kousei");

	for(xIdx=0; xIdx<xCount; xIdx++){ 
	    //売価
		xColumn="txtBaika" + xIdx
		xColumnNew="txtNewBaika" + xIdx
		var txtBaika = ifra_Kousei.contentWindow.document.getElementById("txtBaika" + xIdx);
		var txtNewBaika = ifra_Kousei.contentWindow.document.getElementById("txtNewBaika" + xIdx);
		txtNewBaika.value = txtBaika.value;
		//原価
		xColumn="txtGenka" + xIdx
		xColumnNew="txtNewGenka" + xIdx
		var txtGenka = ifra_Kousei.contentWindow.document.getElementById("txtGenka" + xIdx);
		var txtNewGenka = ifra_Kousei.contentWindow.document.getElementById("txtNewGenka" + xIdx);
		txtNewGenka.value=txtGenka.value;
	}
	//税区分
	for(xIdx=0; xIdx<3; xIdx++){ 
		if (ifra_Kousei.contentWindow.document.getElementById("radZeiKubun_" + xIdx).checked==true){
			ifra_Kousei.contentWindow.document.getElementById("radNewZeiKubun_" + xIdx).checked=true;
		}
	}
	
	//Colspan設定
	xColspan=ifra_Kousei.contentWindow.document.getElementById("hidCount1").value * ifra_Kousei.contentWindow.document.getElementById("hidCount2").value
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount1").value == 0){
		xColspan = ifra_Kousei.contentWindow.document.getElementById("hidCount2").value
	}
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount2").value == 0){
		xColspan = ifra_Kousei.contentWindow.document.getElementById("hidCount1").value
	}
	if(xColspan==0){
		xColspan = 1;
	}
	for(xIdx=0; xIdx<xColspan; xIdx++){
		//新原価率セット
		asGenkaRitsuSet(1,xIdx);
	}
	
}
//複写時インラインフレーム送信データの変更
function asCopySend(){
var xIdx;
var xIdx2;
var xColspan;
var xSend;
var xSend2;
var xSend3;
var xColumn;
var xColumn2;
var xColumn3;
var xCount;
	var ifra_Kousei = document.getElementById("ifra_Kousei");

	//Colspan設定
	xColspan=ifra_Kousei.contentWindow.document.getElementById("hidCount1").value*ifra_Kousei.contentWindow.document.getElementById("hidCount2").value
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount1").value == 0){
		xColspan = ifra_Kousei.contentWindow.document.getElementById("hidCount2").value
	}
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount2").value == 0){
		xColspan = ifra_Kousei.contentWindow.document.getElementById("hidCount1").value
	}
	if(xColspan==0){
		xColspan = 1;
	}

	for(xIdx=0; xIdx<xColspan; xIdx++){
		//売価
		xColumn="txtBaika" + xIdx
		if(xIdx==0){
			xSend = ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			xSend = xSend + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//原価
		xColumn="txtGenka" + xIdx
		xSend = xSend + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		//新売価
		xColumn="txtNewBaika" + xIdx
		xSend = xSend + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		//新原価
		xColumn="txtNewGenka" + xIdx
		xSend = xSend + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;		
		
	}
	frmMeisai.hidCopyData.value=xSend;
	
	//ｻﾌﾞﾒﾆｭｰ
	xSend="";
	xSend2="";
	xSend3="";
	xCount=0;
	for(xIdx=0; xIdx<xColspan; xIdx++){
		xColumn="hidSubMenu" + xIdx;
		xColumn2="hidSubMenuCnt" + xIdx;
		xColumn3="hidSubMenuFlg" + xIdx;
		if(ifra_Kousei.contentWindow.document.getElementById(xColumn3).value == 1){
			if(xCount==0){
				xSend = ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
				xSend2 = xIdx;
				for(xIdx2=0; xIdx2<ifra_Kousei.contentWindow.document.getElementById(xColumn2).value-1; xIdx2++){
					xSend2 = xSend2 + "," + xIdx;
				}
				xSend3 = ifra_Kousei.contentWindow.document.getElementById(xColumn2).value;
			}else{
				xSend = xSend + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
				for(xIdx2=0; xIdx2<ifra_Kousei.contentWindow.document.getElementById(xColumn2).value; xIdx2++){
					xSend2 = xSend2 + "," + xIdx;
				}
				xSend3 = eval(xSend3) + eval(ifra_Kousei.contentWindow.document.getElementById(xColumn2).value);
			}
			xCount = xCount + 1
		}
	}
	frmMeisai.hidSubMenu.value = xSend;
	frmMeisai.hidSubMenuNum.value = xSend2;
	frmMeisai.hidSubMenuAllCnt.value = xSend3;
	
	//税区分
	for(xIdx=0; xIdx<3; xIdx++){
		if (ifra_Kousei.contentWindow.document.getElementById("radZeiKubun_" + xIdx).checked==true){
			frmMeisai.hidZeiKubun.value=ifra_Kousei.contentWindow.document.getElementById("radZeiKubun_" + xIdx).value;
		}
	}
	//新税区分
	for(xIdx=0; xIdx<3; xIdx++){
		if (ifra_Kousei.contentWindow.document.getElementById("radNewZeiKubun_" + xIdx).checked==true){
			frmMeisai.hidNewZeiKubun.value=ifra_Kousei.contentWindow.document.getElementById("radNewZeiKubun_" + xIdx).value;
		}
	}
}

//原価率セット
function asGenkaRitsuSet(xFlg,xIdx){
var xRitsu;
var xBaika;
var xGenka;
var xIdx2;
var xIdx3;
var xSetData;
var xlblFlg;
	var ifra_Kousei = document.getElementById("ifra_Kousei");

    xlblFlg=0;
    if((ifra_Kousei.contentWindow.document.getElementById("hidCount1").value<2)
       &&(ifra_Kousei.contentWindow.document.getElementById("hidCount2").value<2)){
       xlblFlg=1;
    }

	if(xFlg==0){
		xRitsu="hidGenkaRitsu" + xIdx;
		xBaika="txtBaika" + xIdx;
		xGenka="txtGenka" + xIdx;
	}
	if(xFlg==1){
		xRitsu="hidNewGenkaRitsu" + xIdx;
		xBaika="txtNewBaika" + xIdx;
		xGenka="txtNewGenka" + xIdx;
	}
	if(xFlg==9){
		for(xIdx2=0; xIdx2<2; xIdx2++){
			for(xIdx3=0; xIdx3<xIdx; xIdx3++){
				if(xIdx2==0){
					xRitsu="hidGenkaRitsu" + xIdx3;
					xBaika="txtBaika" + xIdx3;
					xGenka="txtGenka" + xIdx3;
				}else{
					xRitsu="hidNewGenkaRitsu" + xIdx3;
					xBaika="txtNewBaika" + xIdx3;
					xGenka="txtNewGenka" + xIdx3;
				}
				if((ifra_Kousei.contentWindow.document.getElementById(xGenka).value!="")&&(ifra_Kousei.contentWindow.document.getElementById(xBaika).value!="") 
				   &&(isNaN(ifra_Kousei.contentWindow.document.getElementById(xGenka).value)==false)&&(isNaN(ifra_Kousei.contentWindow.document.getElementById(xBaika).value)==false)){
					if (ifra_Kousei.contentWindow.document.getElementById(xGenka).value==0||ifra_Kousei.contentWindow.document.getElementById(xBaika).value==0){
						xSetData=0}
					else{
						xSetData=ifra_Kousei.contentWindow.document.getElementById(xGenka).value/ifra_Kousei.contentWindow.document.getElementById(xBaika).value;
						xSetData=Math.round(xSetData*10000)/100}
					
					ifra_Kousei.contentWindow.document.getElementById(xRitsu).value=xSetData;
					if(xIdx2 == 0){
						if(xlblFlg == 1){
							ifra_Kousei.contentWindow.document.getElementById("lblRitsu").innerText=xSetData + "%";
						}else{
							ifra_Kousei.contentWindow.document.getElementById("lblRitsu_" + xIdx3).innerText=xSetData + "%";
						}
					}else{
						if(xlblFlg == 1){
							ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu").innerText=xSetData + "%";
						}else{
							ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu_" + xIdx3).innerText=xSetData + "%";
						}
					}
				}else{
					ifra_Kousei.contentWindow.document.getElementById(xRitsu).value="";
					if(xIdx2 == 0){
						if(xlblFlg == 1){
							ifra_Kousei.contentWindow.document.getElementById("lblRitsu").innerText="";
						}else{
							ifra_Kousei.contentWindow.document.getElementById("lblRitsu_" + xIdx3).innerText="";
						}
					}else{
						if(xlblFlg == 1){
							ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu").innerText="";
						}else{
							ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu_" + xIdx3).innerText="";
						}
					}
				}
			}
		}
	}else{
		if((ifra_Kousei.contentWindow.document.getElementById(xGenka).value!="")&&(ifra_Kousei.contentWindow.document.getElementById(xBaika).value!="") 
		   &&(isNaN(ifra_Kousei.contentWindow.document.getElementById(xGenka).value)==false)&&(isNaN(ifra_Kousei.contentWindow.document.getElementById(xBaika).value)==false)){
			if (ifra_Kousei.contentWindow.document.getElementById(xGenka).value==0||ifra_Kousei.contentWindow.document.getElementById(xBaika).value==0){
				xSetData=0}
			else{
				xSetData=ifra_Kousei.contentWindow.document.getElementById(xGenka).value/ifra_Kousei.contentWindow.document.getElementById(xBaika).value;
				xSetData=Math.round(xSetData*10000)/100}
			ifra_Kousei.contentWindow.document.getElementById(xRitsu).value=xSetData;
			if(xFlg == 0){
				if(xlblFlg == 1){
					ifra_Kousei.contentWindow.document.getElementById("lblRitsu").innerText=xSetData + "%";
				}else{
					ifra_Kousei.contentWindow.document.getElementById("lblRitsu_" + xIdx).innerText=xSetData + "%";
				}
			}else{
				if(xlblFlg == 1){
					ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu").innerText=xSetData + "%";
				}else{
					ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu_" + xIdx).innerText=xSetData + "%";
				}
			}
		}else{
			ifra_Kousei.contentWindow.document.getElementById(xRitsu).value="";
			if(xFlg == 0){	
				if(xlblFlg == 1){
					ifra_Kousei.contentWindow.document.getElementById("lblRitsu").innerText="";
				}else{
					ifra_Kousei.contentWindow.document.getElementById("lblRitsu_" + xIdx).innerText="";
				}
			}else{
				if(xlblFlg == 1){
					ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu").innerText="";
				}else{
					ifra_Kousei.contentWindow.document.getElementById("lblNewRitsu_" + xIdx).innerText="";
				}
			}
		}
	}
}

//ﾒﾆｭｰ部門変更時処理
function asMenuBumonChg(){

<%if agintPhase=2 or agintPhase=3 or agintPhase=4 then%> 
	frmKousei.intGyotaiCd.value=frmMeisai.selGyotaiList.value; //業態CD
	frmCopy.intGyotaiCd.value=frmMeisai.selGyotaiList.value; //業態CD
<%end if%>

	frmKousei.intBumonCd.value=frmMeisai.selBumonList.value; //ﾒﾆｭｰ部門CD
	frmCopy.intBumonCd.value=frmMeisai.selBumonList.value; //ﾒﾆｭｰ部門CD
	frmMeisai.hidGroupCd.value=wkGyotaiTbl[frmMeisai.selBumonList.selectedIndex]; //ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	frmKousei.intGroupCd.value=wkGyotaiTbl[frmMeisai.selBumonList.selectedIndex]; //ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	frmCopy.intGroupCd.value=wkGyotaiTbl[frmMeisai.selBumonList.selectedIndex]; //ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	if(frmKousei.intBumonCd.value=="NOSELECT"){
		frmKousei.intBumonCd.value="" //ﾒﾆｭｰ部門CD
		frmCopy.intBumonCd.value="" //ﾒﾆｭｰ部門CD
		frmKousei.intGroupCd.value="" //ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
		frmCopy.intGroupCd.value="" //ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	}

	frmKousei.submit();

	//店舗設定用データクリア
	<%if agintPhase<>4 then%>
	frmMeisai.hidMishiyoData.value="";
	frmMeisai.hidMishiyoCount.value="";
	frmMishiyo.hidMishiyoData.value="";
	frmMishiyo.hidMishiyoCount.value="";
	<%end if%>
	//未使用店舗インラインフレーム再表示
	frmMishiyo.hidChgFlg.value=0;
	frmMishiyo.submit();

}

//更新データチェック
function asChkKakunin()
{
var xMongon;
	var ifra_Kousei = document.getElementById("ifra_Kousei");
	if(document.frmMeisai.hidPhase.value==8){
		//ﾒﾆｭｰCDブランクチェック
		<% csIsBlank "document.frmMeisai.txtMenuCd","ﾒﾆｭｰCD" %>
		//ﾒﾆｭｰCDを全角から半角へ変換
		<% csToHankaku "document.frmMeisai.txtMenuCd" %>
		//ﾒﾆｭｰCD数値チェック
		<% csIsCode "document.frmMeisai.txtMenuCd" %>
		//ﾒﾆｭｰCD文字数チェック
		if((document.frmMeisai.txtMenuCd.value.length)>(8-ifra_Kousei.contentWindow.document.getElementById("hidColumnCnt").value)){
			xMongon = 8-ifra_Kousei.contentWindow.document.getElementById("hidColumnCnt").value;
			alert("ﾒﾆｭｰCDは" + xMongon + "文字以内で入力してください");
			document.frmMeisai.txtMenuCd.focus();
			return false;
		}
	}
	//ﾒﾆｭｰ名称ブランクチェック
	<% csIsBlank "document.frmMeisai.txtMenuNm","ﾒﾆｭｰ名称" %>
	//ﾒﾆｭｰ名称文字数チェック
	<% csChkLength "document.frmMeisai.txtMenuNm",NAME_MAXLENGTH %>
	//ｶﾅ名称ブランクチェック
	<% csIsBlank "document.frmMeisai.txtMenuKana","ｶﾅ名称" %>
	//ｶﾅ名称文字数チェック
	<% csChkLength "document.frmMeisai.txtMenuKana",30 %>
	if ((document.frmMeisai.txtStartYear.value==""&&document.frmMeisai.selStartMonth.value==99&&document.frmMeisai.selStartDay.value==99)==false){
		//開始年を全角から半角へ変換
		<% csToHankaku "document.frmMeisai.txtStartYear" %>
		//開始年数値チェック
		<% csIsCode "document.frmMeisai.txtStartYear" %>
		//開始日チェック
		<%csChkDate "document.frmMeisai.txtStartYear","document.frmMeisai.selStartMonth","document.frmMeisai.selStartDay"%>
	}
	//開始日ブランクチェック
	<% csIsBlank "document.frmMeisai.txtStartYear","開始日" %>
	if ((document.frmMeisai.txtEndYear.value==""&&document.frmMeisai.selEndMonth.value==99&&document.frmMeisai.selEndDay.value==99)==false){
		//終了日を全角から半角へ変換
		<% csToHankaku "document.frmMeisai.txtEndYear" %>
		//終了日数値チェック
		<% csIsCode "document.frmMeisai.txtEndYear" %>
		//終了日チェック
		<%csChkDate "document.frmMeisai.txtEndYear","document.frmMeisai.selEndMonth","document.frmMeisai.selEndDay"%>
	}
	//日付大小チェック
	if (document.frmMeisai.txtStartYear.value!=""){
		if (afSysDateCompare(0,document.frmMeisai.txtStartYear,document.frmMeisai.selStartMonth,document.frmMeisai.selStartDay,document.frmMeisai.txtEndYear,document.frmMeisai.selEndMonth,document.frmMeisai.selEndDay)==false){return false};
	}

//Start Rev 9.6.1 予約日<開始日 予約日>終了日チェック追加 by doi
	//日付大小チェック
	if (ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value!=""){		
		if (afSysDateCompare(1,document.frmMeisai.txtStartYear,document.frmMeisai.selStartMonth,document.frmMeisai.selStartDay,ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear"),ifra_Kousei.contentWindow.document.getElementById("selYoyakuMonth"),ifra_Kousei.contentWindow.document.getElementById("selYoyakuDay"))==false){return false};
	}
	//日付大小チェック
	if (document.frmMeisai.txtEndYear.value!=""){
		if (afSysDateCompare(1,ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear"),ifra_Kousei.contentWindow.document.getElementById("selYoyakuMonth"),ifra_Kousei.contentWindow.document.getElementById("selYoyakuDay"),document.frmMeisai.txtEndYear,document.frmMeisai.selEndMonth,document.frmMeisai.selEndDay)==false){return false};
	}
//End

	//商品情報文字数チェック
	<% csChkSQL "document.frmMeisai.txtItemData" %>
	<% csChkLength "document.frmMeisai.txtItemData",200 %>
	
    //新消費税率開始日入力チェック
    //数値チェック
    if(document.frmMeisai.selNewTaxStartDate_Y.value!=""){
        <% csIsCode "document.frmMeisai.selNewTaxStartDate_Y" %>
    }

    //必須チェック
	if (!(document.frmMeisai.selNewTaxStartDate_Y.value==""&&
          document.frmMeisai.selNewTaxStartDate_M.value==""&&
          document.frmMeisai.selNewTaxStartDate_D.value=="")){

	    if(document.frmMeisai.selNewTaxStartDate_Y.value==""||
           document.frmMeisai.selNewTaxStartDate_M.value==""||
           document.frmMeisai.selNewTaxStartDate_D.value==""){
	        alert("新消費税率開始日を入力してください。");
	        document.frmMeisai.selNewTaxStartDate_Y.focus();
	        return false;
	    }else{
            //年が～2999のチェックしてなさそう
	        <%csChkDate "document.frmMeisai.selNewTaxStartDate_Y","document.frmMeisai.selNewTaxStartDate_M","document.frmMeisai.selNewTaxStartDate_D"%>
	    }
	}

	//売価・原価チェック
	if(asChkBaikaGenka()==false){
		return false;
	}	
	
return true;
}

//年月チェック(検索ボタン押下時)
function afNengetuChk(xDate,xMonth,xDay)
{
	//月のフォーマット
	if (xMonth.length == 1){
		xDate = xDate + "0" + xMonth;
	}else{
		xDate = xDate + xMonth;
	}
	//日のフォーマット
	if (xDay.length == 1){
		xDate = xDate + "0" + xDay;
	}else{
		xDate = xDate + xDay;
	}
	//システム月以後はエラー
	if (frmMeisai.hidDate.value<xDate){
		alert("予約日はシステム日付から１８０日の間で設定して下さい");
		return false;
	}
		
	return true;
}

//日付大小比較チェック
function afSysDateCompare(xFlg,xYearFrom,xMonthFrom,xDayFrom,xYearTo,xMonthTo,xDayTo)
{
	
	if(xYearTo.value==""){return true;}
	
	var xTaisyoTo;
	var xTaisyoFrom;
			
	//Toのフォーマット
	xTaisyoTo = xYearTo.value;
	if (xMonthTo.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonthTo.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonthTo.value;
	}
	if (xDayTo.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDayTo.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDayTo.value;
	}
			
	//Fromのフォーマット
	xTaisyoFrom = xYearFrom.value;
	if (xMonthFrom.value.length == 1){
		xTaisyoFrom = xTaisyoFrom + "0" + xMonthFrom.value;
	}else{
		xTaisyoFrom = xTaisyoFrom + xMonthFrom.value;
	}
	if (xDayFrom.value.length == 1){
		xTaisyoFrom = xTaisyoFrom + "0" + xDayFrom.value;
	}else{
		xTaisyoFrom = xTaisyoFrom + xDayFrom.value;
	}

	//大小比較
	if (xFlg == 0) {
		if (eval(xTaisyoFrom) > eval(xTaisyoTo)){
			alert("日付の範囲指定が誤っています");
			xYearFrom.focus();
			return false;
		}
	
	} else {
		if (eval(xTaisyoFrom) >= eval(xTaisyoTo)){
			alert("日付の範囲指定が誤っています");
			xYearTo.focus();
			return false;
		}
	}
				
	return true;
}
	
//売価・原価チェック
function asChkBaikaGenka()
{
var xIdx;
var xCount;
var xColspan;
var xColBaika;
var xColGenka;
var xColNewBaika;
var xColnewGenka;
	var ifra_Kousei = document.getElementById("ifra_Kousei");

	//Colspan設定
	xColspan=ifra_Kousei.contentWindow.document.getElementById("hidCount1").value*ifra_Kousei.contentWindow.document.getElementById("hidCount2").value
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount1").value == 0){
		xColspan = ifra_Kousei.contentWindow.document.getElementById("hidCount2").value
	}
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount2").value == 0){
		xColspan = ifra_Kousei.contentWindow.document.getElementById("hidCount1").value
	}
	if(xColspan==0){
		xColspan = 1;
	}
	
	for(xIdx=0; xIdx<xColspan; xIdx++){
		//項目名セット
		xColBaika = "txtBaika" + xIdx;
		xColGenka = "txtGenka" + xIdx;
		xColNewBaika = "txtNewBaika" + xIdx;
		xColNewGenka = "txtNewGenka" + xIdx;
		//売価・原価を全角から半角へ変換
		<% csToHankaku "ifra_Kousei.contentWindow.document.getElementById(xColBaika)" %>
		<% csToHankaku "ifra_Kousei.contentWindow.document.getElementById(xColGenka)" %>
		<% csToHankaku "ifra_Kousei.contentWindow.document.getElementById(xColNewBaika)" %>
		<% csToHankaku "ifra_Kousei.contentWindow.document.getElementById(xColNewGenka)" %>
		//売価・原価数値チェック
		if (csFuncIsCode(ifra_Kousei.contentWindow.document.getElementById(xColBaika),0)==false){return false}
		if (csFuncIsCode(ifra_Kousei.contentWindow.document.getElementById(xColGenka),0)==false){return false}
		if (csFuncIsCode(ifra_Kousei.contentWindow.document.getElementById(xColNewBaika),0)==false){return false}
		if (csFuncIsCode(ifra_Kousei.contentWindow.document.getElementById(xColNewGenka),0)==false){return false}
		//売価・原価はセットで入力
		if((ifra_Kousei.contentWindow.document.getElementById(xColBaika).value=="" && ifra_Kousei.contentWindow.document.getElementById(xColGenka).value!="")||
		   (ifra_Kousei.contentWindow.document.getElementById(xColBaika).value!="" && ifra_Kousei.contentWindow.document.getElementById(xColGenka).value=="")){
			if(ifra_Kousei.contentWindow.document.getElementById(xColBaika).value==""){
				alert("原価を入力する場合、売価を入力してください");
				ifra_Kousei.contentWindow.document.getElementById(xColBaika).focus();
				return false;
			}
			if(ifra_Kousei.contentWindow.document.getElementById(xColGenka).value==""){
				alert("原価を入力する場合、原価を入力してください");
				ifra_Kousei.contentWindow.document.getElementById(xColGenka).focus();
				return false;
			}
		}
		if((ifra_Kousei.contentWindow.document.getElementById(xColNewBaika).value=="" && ifra_Kousei.contentWindow.document.getElementById(xColNewGenka).value!="")||
		   (ifra_Kousei.contentWindow.document.getElementById(xColNewBaika).value!="" && ifra_Kousei.contentWindow.document.getElementById(xColNewGenka).value=="")){
			if(ifra_Kousei.contentWindow.document.getElementById(xColNewBaika).value==""){
				alert("新原価を入力する場合、新売価を入力してください");
				ifra_Kousei.contentWindow.document.getElementById(xColNewBaika).focus();
				return false;
			}
			if(ifra_Kousei.contentWindow.document.getElementById(xColNewGenka).value==""){
				alert("新原価を入力する場合、新原価を入力してください");
				ifra_Kousei.contentWindow.document.getElementById(xColNewGenka).focus();
				return false;
			}
		}
		//新売価・新原価入力時チェック
		if(ifra_Kousei.contentWindow.document.getElementById(xColNewBaika).value!="" && ifra_Kousei.contentWindow.document.getElementById(xColBaika).value==""){
			if(ifra_Kousei.contentWindow.document.getElementById(xColBaika).value==""){
				alert("新原価・新売価を入力する場合、売価・原価を入力してください");
				ifra_Kousei.contentWindow.document.getElementById(xColBaika).focus();
				return false;
			}
		}		
	}
	//売価・原価はいずれか入力要
	xCount = 0;
	for(xIdx=0; xIdx<xColspan; xIdx++){
		xColBaika = "txtBaika" + xIdx;
		if(ifra_Kousei.contentWindow.document.getElementById(xColBaika).value!=""){
			xCount = xCount + 1;
		}
	}
	if(xCount==0){
		alert("原価・売価を入力してください");
		ifra_Kousei.contentWindow.document.getElementById("txtBaika0").focus();
		return false;
	}
	
	if ((ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value==""&&ifra_Kousei.contentWindow.document.getElementById("selYoyakuMonth").value==99&&ifra_Kousei.contentWindow.document.getElementById("selYoyakuDay").value==99)==false){
		//予約年を全角から半角へ変換
		<% csToHankaku "ifra_Kousei.contentWindow.document.getElementById('txtYoyakuYear')" %>
		//予約年数値チェック
		<% csIsCode "ifra_Kousei.contentWindow.document.getElementById('txtYoyakuYear')" %>
		//予約日チェック
		<%csChkDate "ifra_Kousei.contentWindow.document.getElementById('txtYoyakuYear')","ifra_Kousei.contentWindow.document.getElementById('selYoyakuMonth')","ifra_Kousei.contentWindow.document.getElementById('selYoyakuDay')"%>
		//予約日はシステム+180日以降エラー
		if (afNengetuChk(ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value,ifra_Kousei.contentWindow.document.getElementById("selYoyakuMonth").value,ifra_Kousei.contentWindow.document.getElementById("selYoyakuDay").value)==false){
			ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").focus();
			return false;
		}
	}
	//新売価・新原価入力時、予約日必須チェック
	if(ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value==""){
		xCount = 0;
		for(xIdx=0; xIdx<xColspan; xIdx++){
			xColNewBaika = "txtNewBaika" + xIdx;
			if(ifra_Kousei.contentWindow.document.getElementById(xColNewBaika).value!=""){
				xCount = xCount + 1;
			}
		}
		if(xCount>0){
			alert("新原価・新売価を入力する場合、予約日を入力してください");
			ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").focus();
			return false;
		}
	}
	//予約日時、新売価・新原価入力必須チェック
	if(ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value!=""){
		xCount = 0;
		for(xIdx=0; xIdx<xColspan; xIdx++){
			xColNewBaika = "txtNewBaika" + xIdx;
			if(ifra_Kousei.contentWindow.document.getElementById(xColNewBaika).value!=""){
				xCount = xCount + 1;
			}
		}
		if(xCount==0){
			alert("予約日を入力する場合、新原価・新売価を入力してください");
			ifra_Kousei.contentWindow.document.getElementById("txtNewBaika0").focus();
			return false;
		}
	}
	
return true;
}

<% call csFuncIsCode %>

//名称セット
function afSendNm()
{
	if(frmMeisai.hidPhase.value==8){
		//業態名
		frmMeisai.hidGyotaiNm.value=frmMeisai.selGyotaiList[frmMeisai.selGyotaiList.selectedIndex].text;
	}
	//ﾒﾆｭｰ部門名
	frmMeisai.hidBumonNm.value=frmMeisai.selBumonList[frmMeisai.selBumonList.selectedIndex].text;
}

//複写用データの設定
function afSetCopyData(){
var xIdx;
var xColumn;
var xCount;
	var ifra_Kousei = document.getElementById("ifra_Kousei");

	//予約日
	if(ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value!=""){
	frmCopy.strYoyakuDate.value=ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value + "/" + ifra_Kousei.contentWindow.document.getElementById("selYoyakuMonth").value + "/" + ifra_Kousei.contentWindow.document.getElementById("selYoyakuDay").value;
	}
	//項目数設定
	xCount=frmMeisai.hidCount1.value*frmMeisai.hidCount2.value;
	if(frmMeisai.hidCount1.value == 0){
		xCount = frmMeisai.hidCount2.value;
	}
	if(frmMeisai.hidCount2.value == 0){
		xCount = frmMeisai.hidCount1.value;
	}
	if(xCount==0){
		xCount = 1;
	}

	for(xIdx=0; xIdx<xCount; xIdx++){
		//売価
		xColumn="txtBaika" + xIdx;
		if(xIdx == 0){
			frmCopy.hidBaika.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmCopy.hidBaika.value=frmCopy.hidBaika.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//原価
		xColumn="txtGenka" + xIdx;
		if(xIdx == 0){
			frmCopy.hidGenka.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmCopy.hidGenka.value=frmCopy.hidGenka.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//新売価
		xColumn="txtNewBaika" + xIdx;
		if(xIdx == 0){
			frmCopy.hidNewBaika.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmCopy.hidNewBaika.value=frmCopy.hidNewBaika.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//新原価
		xColumn="txtNewGenka" + xIdx;
		if(xIdx == 0){
			frmCopy.hidNewGenka.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmCopy.hidNewGenka.value=frmCopy.hidNewGenka.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
	}

}

//インラインフレームデータをhiddenにセット
function asSetIframeData(){
var xIdx;
var xIdx2;
var xColspan;
var xColumn;
var xColumn2;
var xCount;
	var ifra_Kousei = document.getElementById("ifra_Kousei");

	frmMeisai.hidCount1.value=ifra_Kousei.contentWindow.document.getElementById("hidCount1").value;
	frmMeisai.hidCount2.value=ifra_Kousei.contentWindow.document.getElementById("hidCount2").value;
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount1").value!=0){
		frmMeisai.hidKoumokuNm1.value=ifra_Kousei.contentWindow.document.getElementById("hidKoumokuNm1").value;
	}
	if(ifra_Kousei.contentWindow.document.getElementById("hidCount2").value!=0){
		frmMeisai.hidKoumokuNm2.value=ifra_Kousei.contentWindow.document.getElementById("hidKoumokuNm2").value;
	}
	//Colspan設定
	xColspan=frmMeisai.hidCount1.value*frmMeisai.hidCount2.value
	if(frmMeisai.hidCount1.value == 0){
		xColspan = frmMeisai.hidCount2.value
	}
	if(frmMeisai.hidCount2.value == 0){
		xColspan = frmMeisai.hidCount1.value
	}
	if(xColspan==0){
		xColspan = 1;
	}

	//原価率取得
	asGenkaRitsuSet(9,xColspan);
	
	xAllCount = 0;
	for(xIdx=0; xIdx<xColspan; xIdx++){
		//設定CD1
		if(frmMeisai.hidCount1.value != 0){
			xColumn="hidSetteiCd1" + xIdx;
			if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
				ifra_Kousei.contentWindow.document.getElementById(xColumn).value="";
			}
			if(xIdx == 0){
				frmMeisai.hidSetteiCd1.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
			}else{
				frmMeisai.hidSetteiCd1.value=frmMeisai.hidSetteiCd1.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
			}
		}
		//設定CD2
		if(frmMeisai.hidCount2.value != 0){
			xColumn="hidSetteiCd2" + xIdx;
			if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
				ifra_Kousei.contentWindow.document.getElementById(xColumn).value="";
			}
			if(xIdx == 0){
				frmMeisai.hidSetteiCd2.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
			}else{
				frmMeisai.hidSetteiCd2.value=frmMeisai.hidSetteiCd2.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
			}
		}
		//売価
		xColumn="txtBaika" + xIdx;
		if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
			ifra_Kousei.contentWindow.document.getElementById(xColumn).value="";
		}
		if(xIdx == 0){
			frmMeisai.hidBaika.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmMeisai.hidBaika.value=frmMeisai.hidBaika.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//原価
		xColumn="txtGenka" + xIdx;
		if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
			ifra_Kousei.contentWindow.document.getElementById(xColumn).value="";
		}
		if(xIdx == 0){
			frmMeisai.hidGenka.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmMeisai.hidGenka.value=frmMeisai.hidGenka.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//原価率
		xColumn="hidGenkaRitsu" + xIdx;
		if(xIdx == 0){
			frmMeisai.hidGenkaRitsu.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmMeisai.hidGenkaRitsu.value=frmMeisai.hidGenkaRitsu.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//新売価
		xColumn="txtNewBaika" + xIdx;
		if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
			ifra_Kousei.contentWindow.document.getElementById(xColumn).value="";
		}
		if(xIdx == 0){
			frmMeisai.hidNewBaika.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmMeisai.hidNewBaika.value=frmMeisai.hidNewBaika.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//新原価
		xColumn="txtNewGenka" + xIdx;
		if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
			ifra_Kousei.contentWindow.document.getElementById(xColumn).value="";
		}
		if(xIdx == 0){
			frmMeisai.hidNewGenka.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmMeisai.hidNewGenka.value=frmMeisai.hidNewGenka.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//新原価率
		xColumn="hidNewGenkaRitsu" + xIdx;
		if(xIdx == 0){
			frmMeisai.hidNewGenkaRitsu.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}else{
			frmMeisai.hidNewGenkaRitsu.value=frmMeisai.hidNewGenkaRitsu.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		}
		//サブメニューデータ
		xColumn="hidSubMenuCnt" + xIdx;
		xCount = ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
		xColumn="hidSubMenu" + xIdx;
		if(xCount!=0){
			if(xAllCount == 0){
				frmMeisai.hidSubMenu.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
			}else{
				frmMeisai.hidSubMenu.value=frmMeisai.hidSubMenu.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
			}
		}
		for(xIdx2=0; xIdx2<xCount; xIdx2++){
			if(xAllCount == 0){
				frmMeisai.hidSubMenuNum.value=xIdx;
			}else{
				frmMeisai.hidSubMenuNum.value=frmMeisai.hidSubMenuNum.value + "," + xIdx;
			}
			xAllCount = xAllCount + 1;
		}
	}
	frmMeisai.hidSubMenuAllCnt.value=xAllCount;
	
	//税区分
	for(xIdx=0; xIdx<3; xIdx++){
		if (ifra_Kousei.contentWindow.document.getElementById("radZeiKubun_" + xIdx).checked==true){
			frmMeisai.hidZeiKubun.value=ifra_Kousei.contentWindow.document.getElementById("radZeiKubun_" + xIdx).value;
		}
	}
	//新税区分
	for(xIdx=0; xIdx<3; xIdx++){
		if (ifra_Kousei.contentWindow.document.getElementById("radNewZeiKubun_" + xIdx).checked==true){
			frmMeisai.hidNewZeiKubun.value=ifra_Kousei.contentWindow.document.getElementById("radNewZeiKubun_" + xIdx).value;
		}
	}
	//予約日
	frmMeisai.hidYoyakuYear.value=ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value;
	frmMeisai.hidYoyakuMonth.value=ifra_Kousei.contentWindow.document.getElementById("selYoyakuMonth").value;
	frmMeisai.hidYoyakuDay.value=ifra_Kousei.contentWindow.document.getElementById("selYoyakuDay").value;
	//ﾒﾆｭｰCD桁
	frmMeisai.hidMenuCdKeta.value=ifra_Kousei.contentWindow.document.getElementById("hidMenuCdKeta").value;
	//項目名
	if(frmMeisai.hidCount1.value!=""){
		for(xIdx=0; xIdx<frmMeisai.hidCount1.value; xIdx++){
			xColumn="hidColumnI" + xIdx;
			xColumn2="hidColumnIs" + xIdx;
			if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
				ifra_Kousei.contentWindow.document.getElementById(xColumn).value=""
				ifra_Kousei.contentWindow.document.getElementById(xColumn2).value=""
			}
			if(xIdx == 0){
				frmMeisai.hidColumnI.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
				frmMeisai.hidColumnIs.value=ifra_Kousei.contentWindow.document.getElementById(xColumn2).value;
			}else{
				frmMeisai.hidColumnI.value=frmMeisai.hidColumnI.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
				frmMeisai.hidColumnIs.value=frmMeisai.hidColumnIs.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn2).value;
			}
		}
	}
	if(frmMeisai.hidCount2.value!=""){
		for(xIdx=0; xIdx<frmMeisai.hidCount2.value; xIdx++){
			xColumn="hidColumnII" + xIdx;
			xColumn2="hidColumnIIs" + xIdx;
			if(ifra_Kousei.contentWindow.document.getElementById(xColumn).value==""){
				ifra_Kousei.contentWindow.document.getElementById(xColumn).value=""
				ifra_Kousei.contentWindow.document.getElementById(xColumn2).value=""
			}
			if(xIdx == 0){
				frmMeisai.hidColumnII.value=ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
				frmMeisai.hidColumnIIs.value=ifra_Kousei.contentWindow.document.getElementById(xColumn2).value;
			}else{
				frmMeisai.hidColumnII.value=frmMeisai.hidColumnII.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn).value;
				frmMeisai.hidColumnIIs.value=frmMeisai.hidColumnIIs.value + "," + ifra_Kousei.contentWindow.document.getElementById(xColumn2).value;
			}
		}
	}

}

//表示用ﾒﾆｭｰCDを設定する
function asSetMenu(xData){
	lblMenu.innerText=xData;
}

//disabled解除処理
function asDisabledKaijo(){
	frmMeisai.selBumonList.disabled="";
}

//「更新」ボタン押下時処理
function onClickBtnKoushin() {
    asDisabledKaijo();
    asCopySend();
    frmMeisai.hidPhase.value=9;
    if (asChkKakunin()) {
        afSendNm();
        asSetIframeData();
        frmMeisai.submit();
    }
}
//「削除」ボタン押下時処理
function onClickBtnDelete() {
    asDisabledKaijo();
    asCopySend();
    frmMeisai.hidPhase.value=7;
    afSendNm();
    asSetIframeData();
    frmMeisai.submit();
}
//「複写登録」ボタン押下時処理
function onClickBtnCopyAdd(vstrCopyData) {
    var ifra_Kousei = document.getElementById("ifra_Kousei");
    asDisabledKaijo();
    asCopySend();
    frmMeisai.hidPhase.value=4;
    frmMeisai.action="meisai.asp";
    frmMeisai.hidGroupCd.value = wkGyotaiTbl[frmMeisai.selBumonList.selectedIndex];
    frmMeisai.strYoyakuDate.value = ifra_Kousei.contentWindow.document.getElementById("txtYoyakuYear").value + "/"
                                  + ifra_Kousei.contentWindow.document.getElementById("selYoyakuMonth").value + "/"
                                  + ifra_Kousei.contentWindow.document.getElementById("selYoyakuDay").value;
    frmMeisai.strCopy.value = vstrCopyData;
    frmMeisai.submit();
    asSetIframeData();
}

-->
</script>
<%
end Sub
%>

<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'************************************************************************
Dim xTemp
Dim xAryTemp()
Dim xIdx

on error resume next

	'HTML作成
	call asHTML_HEADDER
	
	'ﾒﾆｭｰ部門disabled有
	agstrBumonDisable = "disabled"
	
	'【メニュー部門マスタ】
	xStr = " SELECT ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰ部門"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd
	xStr = xStr & " ORDER BY ﾒﾆｭｰ部門CD"

	'検索データの取得
	select case cfMkArraySearchData(xStr,agintMenuBumonCnt,agstrMenuBumon,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	
%>
	<script Language="JavaScript">
	<!--
		wkGyotaiTbl = new Array;
		<%for xIdx=0 to agintMenuBumonCnt - 1 %>
			wkGyotaiTbl[<%=xIdx%>] = "<% = agstrMenuBumon(2,xIdx) %>"; //ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
		<%next%>
	-->
	</script>
<%

	'【メニュー詳細マスタ】
	xStr = " SELECT M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ名称"
	xStr = xStr & ",M_ﾒﾆｭｰ詳細.ｶﾅ名称,M_ﾒﾆｭｰ詳細.開始日"
	xStr = xStr & ",CASE WHEN M_ﾒﾆｭｰ詳細.終了日 = '9999/99/99' THEN '' ELSE M_ﾒﾆｭｰ詳細.終了日 END"
	xStr = xStr & ",M_ﾒﾆｭｰ詳細.商品情報,M_ﾒﾆｭｰ詳細.Button_Color"
	xStr = xStr & ",CASE WHEN M_ﾒﾆｭｰ詳細.予約日 = '9999/99/99' THEN '' ELSE M_ﾒﾆｭｰ詳細.予約日 END"
	xStr = xStr & ", M_ﾒﾆｭｰ詳細.新消費税率区分開始日 "
	xStr = xStr & ", M_ﾒﾆｭｰ詳細.消費税率区分 "
	xStr = xStr & ", M_ﾒﾆｭｰ詳細.新消費税率区分 "
	xStr = xStr & " FROM M_ﾒﾆｭｰ詳細 WITH(NOLOCK) "
	xStr = xStr & " INNER JOIN M_ﾒﾆｭｰ部門 WITH(NOLOCK) "
	xStr = xStr & " ON M_ﾒﾆｭｰ詳細.企業CD=M_ﾒﾆｭｰ部門.企業CD"
	xStr = xStr & " AND M_ﾒﾆｭｰ詳細.業態CD=M_ﾒﾆｭｰ部門.業態CD"
	xStr = xStr & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰ部門CD=M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	xStr = xStr & " WHERE M_ﾒﾆｭｰ詳細.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND M_ﾒﾆｭｰ詳細.業態CD = " & agintGyotaiCd
	xStr = xStr & " AND M_ﾒﾆｭｰ詳細.ﾒﾆｭｰCD = " & agintMenuCd

	'検索データの取得
	select case cfMkArraySearchData(xStr,agintMenuCnt,agstrMenuData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asGetMeisai(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	if agintPhase = 0 then
		agintGroupCd = agstrMenuData(1,0)                                               'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
		agintBumonCd = agstrMenuData(0,0)                                               'ﾒﾆｭｰ部門CD
		agstrMenuNm = agstrMenuData(2,0)                                                'ﾒﾆｭｰ名称
		agstrKanaNm = agstrMenuData(3,0)                                                'ｶﾅ名称
		agstrStaDate = agstrMenuData(4,0)                                               '開始日
		agstrEndDate = agstrMenuData(5,0)                                               '終了日
		agstrShouhin = agstrMenuData(6,0)                                               '商品情報
		agstrButtonColor = agstrMenuData(7,0)                                           'ボタンカラー
		agstrYoyakuDate = agstrMenuData(8,0)                                            '予約日
		agstrNewTaxStartDate = agstrMenuData(P_CON_COL_MENU_INFO_NEW_TAX_START_DATE,0)  '新消費税率区分開始日
		aglngTaxKubun = agstrMenuData(P_CON_COL_MENU_INFO_TAX_KUBUN,0)                  '消費税率区分
		aglngNewTaxKubun = agstrMenuData(P_CON_COL_MENU_INFO_NEW_TAX_KUBUN,0)           '新消費税率区分
	end if
	if agintPhase = 1 then 'キャンセル時
		agstrCopyData = Request("hidCopyData") 'インラインフレーム送信用複写データ
	end if
	
	call asMeisaiHTML
		
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名      : asShinkiHTML
'*  機能概要    : ﾌｨｰﾙﾄﾞデータ取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
Dim xIdx
Dim xSql

on error resume next

	'【業態マスタ】
	xSql = "SELECT DISTINCT M_業態.業態CD,M_業態.業態名称 FROM M_業態,M_ﾒﾆｭｰ部門"
	xSql = xSql & " WHERE M_業態.企業CD = M_ﾒﾆｭｰ部門.企業CD"
	xSql = xSql & " AND M_業態.業態CD = M_ﾒﾆｭｰ部門.業態CD"
	xSql = xSql & " AND M_業態.企業CD = " & aglngKigyoCd
	xSql = xSql & " ORDER BY M_業態.業態CD"

	'検索データの取得
	agstrGyotaiResult = cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotai,false)
	select case agstrGyotaiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asShinkiHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	
	'【メニュー部門マスタ】
	xSql = " SELECT 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称 FROM M_ﾒﾆｭｰ部門"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD,ﾒﾆｭｰ部門CD"

	'検索データの取得
	agstrMenuBumonResult = cfMkArraySearchData(xSql,agintMenuBumonCnt,agstrMenuBumon,false)
	select case agstrMenuBumonResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(3)
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asShinkiHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	
	if agintPhase = 4 then '複写
		agintGyotaiCd = request("hidGyotaiCd")	'業態CD
		agintGroupCd = request("hidGroupCd")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
		agintBumonCd = request("selBumonList")	'ﾒﾆｭｰ部門CD
		agintMenuCd = request("txtMenuCd")      'ﾒﾆｭｰCD
		agstrMenuNm = request("txtMenuNm")      'ﾒﾆｭｰ名称
		agstrKanaNm	= request("txtMenuKana")      'ｶﾅ名称
		if request("txtStartYear")<>"" then
		agstrStaDate = request("txtStartYear") & "/" & request("selStartMonth") & "/" & request("selStartDay") '開始日
		else
		agstrStaDate = ""
		end if
		if request("txtEndYear")<>"" then
		agstrEndDate = request("txtEndYear") & "/" & request("selEndMonth") & "/" & request("selEndDay") '終了日
		else
		agstrEndDate = ""
		end if
		agstrShouhin = request("txtItemData")	'商品情報
		agstrButtonColor =  request("radButtonColor") 'ボタンカラー
		agstrYoyakuDate = request("strYoyakuDate") '予約日
		agstrCopyData = Request("hidCopyData") 'インラインフレーム送信用複写データ

        agstrNewTaxStartDate = Request("selNewTaxStartDate_Y") & "/" & request("selNewTaxStartDate_M") & "/" & request("selNewTaxStartDate_D")  '新消費税率区分開始日
        If Not IsDate(agstrNewTaxStartDate) Then
            agstrNewTaxStartDate = ""
        End If
		aglngTaxKubun        = Request("selTaxKubun")         '消費税率区分
		aglngNewTaxKubun     = Request("selNewTaxKubun")      '新消費税率区分
		
		Dim xstrBaseDate
		xstrBaseDate = cfSetDatetime()
		
		'【未使用店舗取得】
		xStr = " SELECT M_未使用.店舗CD,M_店舗.店舗名称"
		xStr = xStr & " FROM M_店舗 with(nolock)"
		xStr = xStr & " LEFT JOIN (SELECT * FROM M_店舗未使用ﾒﾆｭｰ with(nolock) WHERE ﾒﾆｭｰCD = " & agintMenuCd & ")M_未使用"
		xStr = xStr & " ON M_店舗.企業CD=M_未使用.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD=M_未使用.店舗CD"
		xStr = xStr & " LEFT JOIN  M_地区 with(nolock)"
		xStr = xStr & " ON M_店舗.企業CD=M_地区.企業CD"
		xStr = xStr & " AND M_店舗.地区CD=M_地区.地区CD"
		xStr = xStr & " LEFT JOIN M_店舗詳細 with(nolock)" 
		xStr = xStr & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " LEFT JOIN M_企業修正 with(nolock)"
		xStr = xStr & " ON M_店舗.企業CD = M_企業修正.企業CD"
		xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND M_店舗.業態CD = " & agintGyotaiCd
		xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
		xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xStr = xStr & " ELSE '9999/99/99' END)>='" & xstrBaseDate & "'"
		xStr = xStr & " ORDER BY M_地区.地区CD,M_店舗.店舗CD"

		select case cfMkArraySearchData(xStr,agintMishiyoMenuCnt,agstrMishiyoMenu,false)
		case SQL_NG
		'DBエラー時処理
			call csOutputLogTxt(err.number, "asShinkiHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call asDisplayMsg(99)
			exit sub
		end select
	
		agintMishiyoDataCnt = 0
		for xIdx = 0 to agintMishiyoMenuCnt - 1
			if IsNull(agstrMishiyoMenu(0,xIdx)) = false then
				if agintMishiyoDataCnt = 0 then
					agstrMishiyoData = agstrMishiyoMenu(0,xIdx)
					agstrMishiyoNm = agstrMishiyoMenu(1,xIdx)
				else
					agstrMishiyoData = agstrMishiyoData & "," &agstrMishiyoMenu(0,xIdx)
					agstrMishiyoNm = agstrMishiyoNm & "," &agstrMishiyoMenu(1,xIdx)
				end if
				agintMishiyoDataCnt = agintMishiyoDataCnt + 1
			end if
		next
		
	end if
	if agintPhase = 3 then 'キャンセル時
		agstrCopyData = Request("hidCopyData") 'インラインフレーム送信用複写データ
	end if
	if agintPhase = 2 then '新規ボタン押下時
		agintGyotaiCd = agstrMenuBumon(0,0)		'業態CD
		agintGroupCd = agstrMenuBumon(1,0)		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
		agintBumonCd = agstrMenuBumon(2,0)		'ﾒﾆｭｰ部門CD
		agintMenuCd = ""		                'ﾒﾆｭｰCD
		agstrMenuNm = ""		                'ﾒﾆｭｰ名称
		agstrKanaNm	= ""		                'ｶﾅ名称
		agstrStaDate = ""		                '開始日
		agstrEndDate = ""		                '終了日
		agstrShouhin = ""		                '商品情報
		agstrButtonColor = ""                   'ボタンカラー
		agstrYoyakuDate = ""                    '予約日
	end if
	
	'セレクトボックス切替
	cgstrSecondValueNm = "valBumon"             'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"              'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm = "cntBumon"             'ﾒﾆｭｰ部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrGyotai,cgintFirst)      '配列セット(業態)
	call csMoveArray(agstrMenuBumon,cgintSecond)  '配列セット(ﾒﾆｭｰ部門)
	call csMakeSecondArray(agstrMenuBumonResult,agintGyotaiCnt,0,0,2,3)	'Java配列セット
	call csChgSecondListValue
	
	'ﾒﾆｭｰ部門disabled無
	agstrBumonDisable = ""
	
	'HTML作成
	call asHTML_HEADDER
	
%>
<script Language="JavaScript">
<!--
//業態CD変更時処理
function asGyotaiChg(xValue){
var xCount;
xCount=0;
	//ﾒﾆｭｰ部門に対応するﾒﾆｭｰｸﾞﾙｰﾌﾟCDを配列に設定
	wkGyotaiTbl = new Array;
	<%for xIdx=0 to agintMenuBumonCnt - 1 %>
		if(xValue=="<% = agstrMenuBumon(0,xIdx) %>"){
			wkGyotaiTbl[xCount] = "<% = agstrMenuBumon(1,xIdx) %>"; //ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
			xCount=xCount+1;
		}
	<%next%>
	frmMeisai.hidGyotaiCd.value=xValue;
	<%if agintPhase <> 4 and agintPhase <> 3 then%>
	frmKousei.submit();
	<%end if%>
	
}
function asGyotaiChg2(){
	//店舗設定用データクリア
	frmMeisai.hidMishiyoData.value="";
	frmMeisai.hidMishiyoNm.value="";
	frmMeisai.hidMishiyoCount.value="";
	frmMishiyo.hidMishiyoData.value="";
	frmMishiyo.hidMishiyoCount.value="";
	frmMishiyo.intGyotaiCd.value=document.frmMeisai.selGyotaiList.value;
	frmMishiyo.intMenuCd.value=document.frmMeisai.txtMenuCd.value;
	frmMishiyo.hidChgFlg.value=1;
	//未使用店舗インラインフレーム再表示
	frmMishiyo.submit();
}
//店舗設定クリック時、店舗CDチェック
function asChkTenpoSettei(){
	//ﾒﾆｭｰCDブランクチェック
	<% csIsBlank "document.frmMeisai.txtMenuCd","ﾒﾆｭｰCD" %>
	//ﾒﾆｭｰCDを全角から半角へ変換
	<% csToHankaku "document.frmMeisai.txtMenuCd" %>
	//ﾒﾆｭｰCD数値チェック
	<% csIsCode "document.frmMeisai.txtMenuCd" %>
	
	return true;
}
//未使用店舗データをhiddenに設定
function asSetMishiyo(xAllCount,xData,xName,xCount){

	frmMeisai.hidAllCount.value=xAllCount;
	frmMeisai.hidMishiyoData.value=xData;
	frmMeisai.hidMishiyoNm.value=xName;
	frmMeisai.hidMishiyoCount.value=xCount;
	frmMishiyo.hidMishiyoData.value=xData;
	frmMishiyo.hidMishiyoCount.value=xCount;
}

-->
</script>

<BODY onload="csChgSecondListValue(frmMeisai.selBumonList,frmMeisai.selGyotaiList.selectedIndex,<%=agintBumonCd%>,false,false,valBumon,txtBumon,cntBumon);asGyotaiChg(frmMeisai.selGyotaiList.value);<%if agintPhase = 4 then%>asSetMishiyo(<%=agintMishiyoMenuCnt%>,'<%=agstrMishiyoData%>','<%=agstrMishiyoNm%>',<%=agintMishiyoDataCnt%>);<%end if%>">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<INPUT type="hidden" name="hidPhase" value="<%=agintPhase%>">
			<table WIDTH="725px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr HEIGHT="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" WIDTH="100px"><font color="white">業態名称</font></td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="hidden" name="hidGyotaiNm" value="">
					<select size="1" id="GyotaiList" name="selGyotaiList" style="WIDTH:100%"
				     onchange="csChgSecondListValue(frmMeisai.selBumonList,frmMeisai.selGyotaiList.selectedIndex,<%=agintBumonCd%>,false,false,valBumon,txtBumon,cntBumon);asGyotaiChg(frmMeisai.selGyotaiList.value);
				               asMenuBumonChg();asGyotaiChg2();">
<%
				call csMakeList(agstrGyotai,0,1,agintGyotaiCd,false,agintGyotaiCnt)
%>
					</select>
				</td>
			</tr>		
			<tr HEIGHT="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰCD</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
					<input type="text" name="txtMenuCd" value="<%=agintMenuCd%>" maxlength="8"></td>
			</tr>
<%
			call asCommonHTML()
%>			
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" WIDTH="370px" HEIGHT="26px">
			<tr HEIGHT="26px">
				<td align="center">
					<input type="button" value="登録" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="asCopySend();frmMeisai.hidPhase.value=8;frmMeisai.hidGyotaiCd.value=frmMeisai.selGyotaiList.value;
					if(asChkKakunin()){afSendNm();asSetIframeData();frmMeisai.submit();}" 
					id="button1" name="btnKoushin"></td>
				<td align="center">
					<input type="button" value="店舗設定" style="HEIGHT: 25px; WIDTH: 110px" id="button4" name="btnTenpo" 
					onclick="if(asChkTenpoSettei()){parent.fraTitle.asOpenWinTenpo(frmMeisai.selGyotaiList.value,frmMeisai.txtMenuCd.value);}"></td>
				<td align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset" 
					onclick="parent.fraCommand.frmShinki.submit();"></td>
			</table>
			<p>
			<%'未使用店舗一覧インラインフレーム%>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr height="">
				<td colspan="2">
					<iframe src="./ifra_Mishiyo.asp?intGyotaiCd=<%=agintGyotaiCd%>&intMenuCd=<%=agintMenuCd%>&hidMishiyoData=<%=Request("hidMishiyoData")%>&hidMishiyoCount=<%=Request("hidMishiyoCount")%>&hidPhase=<%=agintPhase%>"	
					name="ifra_Mishiyo" id="ifra_Mishiyo" scrolling="no" frameborder="0" width="725px" height="200px"　marginheight=0 marginwidth=0 framespacing=0>
					</iframe>
				</td>
			</tr>
			</table>
		</form>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="selHyoujiKensuList"></form>
		<form action="./ifra_Kousei.asp"
		      method="POST" name="frmKousei" onsubmit="return false" target="ifra_Kousei">
		     <input type="hidden" name="hidPhase" value="<%=agintPhase%>">
		     <input type="hidden" name="intGyotaiCd" value="<%=agintGyotaiCd%>">
		     <input type="hidden" name="intGroupCd" value="<%=agintGroupCd%>">
		     <input type="hidden" name="intBumonCd" value="<%=agintBumonCd%>">
		     <input type="hidden" name="intMenuCd" value="<%=agintMenuCd%>">
		     <input type="hidden" name="strYoyakuDate" value="<%=agstrYoyakuDate%>">
		</form>
		<form action="./ifra_Mishiyo.asp"
		      method="POST" name="frmMishiyo" onsubmit="return false" target="ifra_Mishiyo">
		     <input type="hidden" name="hidChgFlg" value=0>
		     <input type="hidden" name="hidPhase" value="<%=agintPhase%>">
		     <input type="hidden" name="intGyotaiCd" value="<%=agintGyotaiCd%>">
		     <input type="hidden" name="intMenuCd" value="<%=agintMenuCd%>">
		     <input type="hidden" name="hidMishiyoData" value="">
		     <input type="hidden" name="hidMishiyoCount" value="">
		</form></td></tr>
		<form action="./ifra_Kousei.asp"
		      method="POST" name="frmCopy" onsubmit="return false" target="ifra_Kousei">
		     <input type="hidden" name="hidPhase" value="4">
		     <input type="hidden" name="intGyotaiCd" value="<%=agintGyotaiCd%>">
		     <input type="hidden" name="intGroupCd" value="<%=agintGroupCd%>">
		     <input type="hidden" name="intBumonCd" value="<%=agintBumonCd%>">
		     <input type="hidden" name="intMenuCd" value="">
		     <input type="hidden" name="strYoyakuDate" value="">
		     <input type="hidden" name="hidBaika" value="">
		     <input type="hidden" name="hidGenka" value="">
		     <input type="hidden" name="hidZeiKubun" value="">
		     <input type="hidden" name="hidNewBaika" value="">
		     <input type="hidden" name="hidNewGenka" value="">
		     <input type="hidden" name="hidNewZeiKubun" value="">
		</form>
	</table>
</BODY>
</HTML>
<%	
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名      : asMeisaiHTML
'*  機能概要    : 明細表示時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

%>
<BODY>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<form action="kakunin.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<INPUT type="hidden" name="hidPhase" value="<%=agintPhase%>">
			<table WIDTH="725px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr HEIGHT="26px">
				<td width="118px;" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰCD</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">&nbsp;<label id="lblMenu"></label>
					<input type="hidden" name="txtMenuCd" value="<%=agintMenuCd%>"></td></tr>
<%
			call asCommonHTML()
%>			
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" WIDTH="370px" HEIGHT="26px">
			<tr HEIGHT="26px">
				<td align="center">
					<input type="button" value="更新" id="button1" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="onClickBtnKoushin()" ></td>
				<td align="center">
					<input type="button" value="店舗設定" style="HEIGHT: 25px; WIDTH: 110px" id="button4" name="btnTenpo" 
					onclick="javascript:parent.fraTitle.asOpenWinTenpo(<%=agintGyotaiCd%>,<%=agintMenuCd%>);"></td>
				<td align="center">
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset" 
					onclick="frmMeisai.hidPhase.value=0;
					         frmMeisai.action='meisai.asp?hidGyotaiCd=<%=agintGyotaiCd%>&hidMenuCd=<%=agintMenuCd%>';
					         frmMeisai.submit();">
				</td>
				<td align="center">
					<input type="button" value="削除" id="button2" name="btnDelete" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="onClickBtnDelete()" <%=apstrEnable%>></td>
				<td align="center">
					<input type="button" value="複写登録" id="button3" name="btnCopyAdd" style="HEIGHT: 25px; WIDTH: 110px" 
					onclick="onClickBtnCopyAdd('<%=agstrCopyData%>')" ></td>
			</tr>
			</table>
			<p>
			<%'未使用店舗一覧インラインフレーム%>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr height="">
				<td colspan="2">
					<iframe src="./ifra_Mishiyo.asp?intGyotaiCd=<%=agintGyotaiCd%>&intMenuCd=<%=agintMenuCd%>&hidMishiyoData=<%=Request("hidMishiyoData")%>&hidMishiyoCount=<%=Request("hidMishiyoCount")%>&hidPhase=<%=agintPhase%>"
					name="ifra_Mishiyo" id="ifra_Mishiyo" scrolling="no" frameborder="0" width="725px" height="200px"　marginheight=0 marginwidth=0 framespacing=0>
					</iframe>
				</td>
			</tr>
			</table>
			<p>
		</form>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="selHyoujiKensuList"></form>
		<form action="./ifra_Kousei.asp"
		      method="POST" name="frmKousei" onsubmit="return false" target="ifra_Kousei">
		     <input type="hidden" name="hidPhase" value="<%=agintPhase%>">
		     <input type="hidden" name="intGyotaiCd" value="<%=agintGyotaiCd%>">
		     <input type="hidden" name="intGroupCd" value="<%=agintGroupCd%>">
		     <input type="hidden" name="intBumonCd" value="<%=agintBumonCd%>">
		     <input type="hidden" name="intMenuCd" value="<%=agintMenuCd%>">
		     <input type="hidden" name="strYoyakuDate" value="<%=agstrYoyakuDate%>">
		</form>
		<form action="./ifra_Mishiyo.asp"
		      method="POST" name="frmMishiyo" onsubmit="return false" target="ifra_Mishiyo">
		     <input type="hidden" name="hidChgFlg" value=0>
		     <input type="hidden" name="hidPhase" value="<%=agintPhase%>">
		     <input type="hidden" name="intGyotaiCd" value="<%=agintGyotaiCd%>">
		     <input type="hidden" name="intMenuCd" value="<%=agintMenuCd%>">
		     <input type="hidden" name="hidMishiyoData" value="">
		     <input type="hidden" name="hidMishiyoCount" value="">
		</form>

		<form action="./ifra_Kousei.asp"
		      method="POST" name="frmCopy" onsubmit="return false" target="ifra_Kousei">
		     <input type="hidden" name="hidPhase" value="4">
		     <input type="hidden" name="intGyotaiCd" value="<%=agintGyotaiCd%>">
		     <input type="hidden" name="intGroupCd" value="<%=agintGroupCd%>">
		     <input type="hidden" name="intBumonCd" value="<%=agintBumonCd%>">
		     <input type="hidden" name="intMenuCd" value="">
		     <input type="hidden" name="strYoyakuDate" value="">
		     <input type="hidden" name="hidBaika" value="">
		     <input type="hidden" name="hidGenka" value="">
		     <input type="hidden" name="hidZeiKubun" value="">
		     <input type="hidden" name="hidNewBaika" value="">
		     <input type="hidden" name="hidNewGenka" value="">
		     <input type="hidden" name="hidNewZeiKubun" value="">
		</form>

		</td></tr>	
	</table>
</BODY>
</HTML>
<%
End sub
%>
<% 
Sub asCommonHTML()
'************************************************************************
'*  関数名      : asCommonHTML 
'*  機能概要    : 共通部のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim apintIdx
Dim xChecked(7)
Dim xStaYear
Dim xStaMonth
Dim xStaDay
Dim xEndYear
Dim xEndMonth
Dim xEndDay

'開始日値設定
if agstrStaDate = "" then
	xStaYear=""
	xStaMonth="0"
	xStaDay="0"	
else
	xStaYear=Year(agstrStaDate)
	xStaMonth=Month(agstrStaDate)
	xStaDay=Day(agstrStaDate)
end if
'終了日値設定
if agstrEndDate = "" then
	xEndYear=""
	xEndMonth="0"
	xEndDay="0"	
else
	xEndYear=Year(agstrEndDate)
	xEndMonth=Month(agstrEndDate)
	xEndDay=Day(agstrEndDate)
end if
'ボタンカラーチェック設定
if agstrButtonColor<>"" then
	select case agstrButtonColor
	Case "LightPink"
		xChecked(0)="checked"
	Case "DarkOrange"
		xChecked(1)="checked"
	Case "Yellow"
		xChecked(2)="checked"
	Case "White"
		xChecked(3)="checked"
	Case "LimeGreen"
		xChecked(4)="checked"
	Case "PaleGreen"
		xChecked(5)="checked"
	Case "Aqua"
		xChecked(6)="checked"
	Case "Silver"
		xChecked(7)="checked"
	end select
else
	xChecked(7)="checked"
end if

'消費税率区分セレクトボックス作成用
Dim xListTaxSelectBox(1, 1)
xListTaxSelectBox(0, 0) = "0"
xListTaxSelectBox(1, 0) = "軽減"
xListTaxSelectBox(0, 1) = "1"
xListTaxSelectBox(1, 1) = "標準"
    
%>
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" WIDTH="114px"><font color="white">ﾒﾆｭｰ名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
		   <INPUT type="text" name="txtMenuNm" value="<%=agstrMenuNm%>" style="HEIGHT: 22px; WIDTH: 550px" maxlength="<%=NAME_MAXLENGTH%>">
		</td>
	</tr>
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｶﾅ名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
		   <INPUT type="text" name="txtMenuKana" value="<%=agstrKanaNm%>" style="HEIGHT: 22px; WIDTH: 550px" maxlength="30">
		</td>
	</tr>
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始日</font></td>
		<td NOWRAP HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<INPUT type ="text" name="txtStartYear" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=xStaYear%>">年
			<select size="1" name="selStartMonth" style="WIDTH: 40px">
			<option value="99" >&nbsp;</option>
<%	for apintIdx = 1 to 12%>
<%		if cint(apintIdx) = cint(xStaMonth) then%>
			<option value="<%=right("00" & apintIdx,2)%>" selected><%=apintIdx %></option>
<%		else%>
			<option value="<%=right("00" & apintIdx,2)%>"><%=apintIdx %></option>
<%		end if%>
<%	next %>
			</select>月
			<select size ="1" name="selStartDay" style="WIDTH: 40px">
			<option value="99">&nbsp;</option>
<%	for apintIdx = 1 to 31%>
<%		if cint(apintIdx) = cint(xStaDay) then%>
			<option value="<%=right("00" & apintIdx,2)%>" selected><%=apintIdx %></option>
<%		else%>
			<option value="<%=right("00" & apintIdx,2)%>"><%=apintIdx %></option>
<%		end if%>
<%	next %>
			</select>日
		</td>
	</tr>
	<tr HEIGHT="26px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日</font></td>
		<td NOWRAP HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<INPUT type ="text" name="txtEndYear" style="WIDTH: 40px" style="text-align:right" maxlength="4" value="<%=xEndYear%>">年
			<select size="1" name="selEndMonth" style="WIDTH: 40px">
			<option value="99" >&nbsp;</option>
<%	for apintIdx = 1 to 12%>
<%		if cint(apintIdx) = cint(xEndMonth) then%>
			<option value="<%=right("00" & apintIdx,2)%>" selected><%=apintIdx %></option>
<%		else%>
			<option value="<%=right("00" & apintIdx,2)%>"><%=apintIdx %></option>
<%		end if%>
<%	next %>
			</select>月
			<select size ="1" name="selEndDay" style="WIDTH: 40px">
			<option value="99">&nbsp;</option>
<%	for apintIdx = 1 to 31%>
<%		if cint(apintIdx) = cint(xEndDay) then%>
			<option value="<%=right("00" & apintIdx,2)%>" selected><%=apintIdx %></option>
<%		else%>
			<option value="<%=right("00" & apintIdx,2)%>"><%=apintIdx %></option>
<%		end if%>
<%	next %>
			</select>日
		</td>
	</tr>
	<tr>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
			<font color="white">商品情報</font></td>
		<td NOWRAP align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<textarea name="txtItemData" cols="20" rows="3" align="left" wrap="soft" style="WIDTH: 550px;resize: none;"><%=agstrShouhin%></textarea>
		</td>
	</tr>
	<tr><td NOWRAP align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp※改行の文字数は２で数えます</td></tr>
	<tr>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ボタンカラー</font></td>
		<td NOWRAP align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<table align="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td width="2px"></td>
					<td width="50px" bgcolor="LightPink">
						<input type="radio" name="radButtonColor" value="LightPink" onclick="" <%=xChecked(0)%>>
					</td><%'ライトピンク%>
					<td width="5px"></td>
					<td width="50px" bgcolor="DarkOrange">
						<input type="radio" name="radButtonColor" value="DarkOrange" onclick="" <%=xChecked(1)%>>
					</td><%'ダークオレンジ%>
					<td width="5px"></td>
					<td width="50px" bgcolor="Yellow">
						<input type="radio" name="radButtonColor" value="Yellow" onclick="" <%=xChecked(2)%>>
					</td><%'イエロー%>
					<td width="5px"></td>
					<td width="50px" bgcolor="White">
						<input type="radio" name="radButtonColor" value="White" onclick="" <%=xChecked(3)%>>
					</td><%'ホワイト%>
				</tr>
				<tr height="2px"><td></td></tr>
				<tr>
					<td width="2px"></td>
					<td bgcolor="LimeGreen">
						<input type="radio" name="radButtonColor" value="LimeGreen" onclick="" <%=xChecked(4)%>>
					</td><%'ライムグリーン%>
					<td width="5px"></td>
					<td bgcolor="PaleGreen">
						<input type="radio" name="radButtonColor" value="PaleGreen" onclick="" <%=xChecked(5)%>>
					</td><%'パールグリーン%>
					<td width="5px"></td>
					<td bgcolor="Aqua">
						<input type="radio" name="radButtonColor" value="Aqua" onclick="" <%=xChecked(6)%>>
					</td><%'アクア%>
					<td width="5px"></td>
					<td bgcolor="Silver">
						<input type="radio" name="radButtonColor" value="Silver" onclick="" <%=xChecked(7)%>>
					</td><%'シルバー%>
				</tr>
			</table>
		</td>
	</tr>
	<tr height="26px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ部門</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hidBumonNm" value="">
			<select size="1" id="BumonList" name="selBumonList" style="WIDTH:100%" 
			 onchange="asMenuBumonChg();" <%=agstrBumonDisable%>>
<%
		if agintPhase=0 or agintPhase=1 then 
			call csMakeList(agstrMenuBumon,0,1,agintBumonCd,false,agintMenuBumonCnt)
		end if
%>
			</select>
		</td>
	</tr>
	<tr height="26px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">消費税率区分</font></td>
		<td NOWRAP align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="selTaxKubun" name="selTaxKubun">
            <%Call csMakeTblList3(xListTaxSelectBox, 2, 0, 1, aglngTaxKubun, NULL ,NULL )%>
			</select>
		</td>
	</tr>
	<tr height="26px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新消費税率開始日</font></td>
		<td NOWRAP align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">

			<INPUT type ="text" name="selNewTaxStartDate_Y" style="WIDTH: 40px" style="text-align:left" maxlength="4" value="<%
                If cfYear(agstrNewTaxStartDate) <> "9999" Then
                    %><%cwStr(cfYear(agstrNewTaxStartDate))%><%
                Else
                    %> <%
                End If
                %>">年

            <select id="selNewTaxStartDate_M" name="selNewTaxStartDate_M" aspitdate="true">
                <% Call csMakeNumberList(1, 12, 2, cfMonth(agstrNewTaxStartDate), "") %>
            </select>月
            <select id="selNewTaxStartDate_D" name="selNewTaxStartDate_D" aspitdate="true">
                <% Call csMakeNumberList(1, 31, 2, cfDay(agstrNewTaxStartDate), "") %>
            </select>日
		</td>
	</tr>
	<tr height="26px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新消費税率区分</font></td>
		<td NOWRAP align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="selNewTaxKubun" name="selNewTaxKubun">
            <%Call csMakeTblList3(xListTaxSelectBox, 2, 0, 1, aglngNewTaxKubun, NULL ,NULL )%>
			</select>
		</td>
	</tr>
	</table>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td colspan="2">
			<iframe src="./ifra_Kousei.asp?intGyotaiCd=<%=agintGyotaiCd%>&intGroupCd=<%=agintGroupCd%>&intBumonCd=<%=agintBumonCd%>&intMenuCd=<%=agintMenuCd%>&
			strYoyakuDate=<%=agstrYoyakuDate%>&strCopy=<%=agstrCopyData%>&hidSubMenu=<%=Request("hidSubMenu")%>&hidSubMenuNum=<%=Request("hidSubMenuNum")%>&hidSubMenuAllCnt=<%=Request("hidSubMenuAllCnt")%>&hidPhase=<%=agintPhase%>&hidZeiKubun=<%=Request("hidZeiKubun")%>&hidNewZeiKubun=<%=Request("hidNewZeiKubun")%>"
			name="ifra_Kousei" id="ifra_Kousei" scrolling="auto" frameborder="0" width="725px" height="357px" marginheight=0 marginwidth=0 framespacing=0>
			</iframe>
		</td>
	</tr>
	<input type="hidden" name="hidGyotaiCd" value="<%=agintGyotaiCd%>">
	<input type="hidden" name="hidBumonCd" value="<%=agintBumonCd%>">
	<input type="hidden" name="hidGroupCd" value="<%=agintGroupCd%>">
	<input type="hidden" name="hidCount1" value="0">
	<input type="hidden" name="hidCount2" value="0">
	<input type="hidden" name="hidKoumokuNm1" value="">
	<input type="hidden" name="hidKoumokuNm2" value="">
	<input type="hidden" name="hidSetteiCd1" value="">
	<input type="hidden" name="hidSetteiCd2" value="">
	<input type="hidden" name="hidMenuCdKeta" value="">
	<input type="hidden" name="hidBaika" value="">
	<input type="hidden" name="hidGenka" value="">
	<input type="hidden" name="hidGenkaRitsu" value="">
	<input type="hidden" name="hidZeiKubun" value="">
	<input type="hidden" name="hidNewBaika" value="">
	<input type="hidden" name="hidNewGenka" value="">
	<input type="hidden" name="hidNewGenkaRitsu" value="">
	<input type="hidden" name="hidNewZeiKubun" value="">
	<input type="hidden" name="hidColumnI" value="">
	<input type="hidden" name="hidColumnII" value="">
	<input type="hidden" name="hidColumnIs" value="">
	<input type="hidden" name="hidColumnIIs" value="">
	<input type="hidden" name="hidYoyakuYear" value="">
	<input type="hidden" name="hidYoyakuMonth" value="">
	<input type="hidden" name="hidYoyakuDay" value="">
	<input type="hidden" name="hidMishiyoData" value="<%=Request("hidMishiyoData")%>">
	<input type="hidden" name="hidMishiyoNm" value="<%=Request("hidMishiyoNm")%>">
	<input type="hidden" name="hidMishiyoCount" value="<%=Request("hidMishiyoCount")%>">
	<input type="hidden" name="hidAllCount" value="<%=Request("hidAllCount")%>">
	<input type="hidden" name="hidSubMenu" value="">
	<input type="hidden" name="hidSubMenuNum" value="">
	<input type="hidden" name="hidSubMenuAllCnt" value="">
	<input type="hidden" name="strYoyakuDate" value=""> <%'複写用%>
	<input type="hidden" name="strCopy" value=""> <%'複写用%>
	<input type="hidden" name="hidCopyData" value="">
	<input type="hidden" name="hidDate" value="<%=cstr(YEAR(DATEADD("D",180,NOW))) & CSTR(RIGHT("00" & MONTH(DATEADD("D",180,NOW)),2)) & CSTR(DAY(DATEADD("D",180,NOW)))%>">
	<input type="hidden" name="hidNewTaxStartDateYear" value="">
	<input type="hidden" name="hidNewTaxStartDateMonth" value="">
	<input type="hidden" name="hidNewTaxStartDateDay" value="">
	<input type="hidden" name="hidTaxKubun" value="">
	<input type="hidden" name="hidNewTaxKubun" value="">

	</table>

<%
end sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/04 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'************************************************************************
	Dim xTemp
	Dim apintRecCont    '処理件数
	Dim xCount

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("hidGyotaiCd")
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	'M_ﾒﾆｭｰ部門存在チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ﾒﾆｭｰ部門 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ部門CD = " & Request("hidBumonCd")
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	
	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰ名称 FROM M_ﾒﾆｭｰ詳細"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("hidGyotaiCd")  & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)
		else
			
			objConn.BeginTrans	'トランザクション開始

			'■■■■■ M_ﾒﾆｭｰ詳細の更新 ■■■■■■■■■■■■■■■■■■■■
			xStr = " UPDATE M_ﾒﾆｭｰ詳細 SET"
			xStr = xStr & " ﾒﾆｭｰ名称 = '" & Request("hidMenuNm") & "'" 
			xStr = xStr & ",ｶﾅ名称 = '" & Request("hidMenuKana") & "'"
			xStr = xStr & ",開始日 = '" & Request("hidStartYear") & "/" & Request("hidStartMonth") & "/" & Request("hidStartDay") & "'"
			if Request("hidEndYear") <> "" then
				xStr = xStr & ",終了日 = '" & Request("hidEndYear") & "/" & Request("hidEndMonth") & "/" & Request("hidEndDay") & "'"
			else
				xStr = xStr & ",終了日 ='9999/99/99'"
			end if
			xStr = xStr & ",ﾒﾆｭｰ部門CD = " & Request("hidBumonCd")
			xStr = xStr & ",商品情報 = '" & Request("hidItemData") & "'"
			xStr = xStr & ",Button_Color = '" & Request("hidButtonColor") & "'"
			if Request("hidYoyakuYear") <> "" then
				xStr = xStr & ",予約日 = '" & Request("hidYoyakuYear") & "/" & Request("hidYoyakuMonth") & "/" & Request("hidYoyakuDay") & "'"
			else
				xStr = xStr & ",予約日 ='9999/99/99'"
			end if
			xStr = xStr & ",新消費税率区分開始日 ='" & Request("hidNewTaxStartDateYear") & "/" & Request("hidNewTaxStartDateMonth") & "/" & Request("hidNewTaxStartDateDay") & "'"
			xStr = xStr & ",消費税率区分 =" & Request("hidTaxKubun")
			xStr = xStr & ",新消費税率区分 =" & Request("hidNewTaxKubun")
			xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "'"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
			xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
			xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
			
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
                objConn.RollbackTrans 'ロールバック
				exit sub
			else
				call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			
			'登録/更新共通部
			if afDelIns(0)=false then
				call asDisplayMsg(99)
				objConn.RollbackTrans 'ロールバック
				exit sub
			end if

			objConn.CommitTrans 'コミット
			
			call asDisplayMsg(6)

		end if
	end if
		
End sub
%>
<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: asTourokuHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/05 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'************************************************************************
	Dim xTemp
	Dim xIdx
	Dim xCount
	Dim xarySetteiCd1   '設定CD1
	Dim xarySetteiCd2   '設定CD2

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("hidGyotaiCd")
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select
	'M_ﾒﾆｭｰ部門存在チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ﾒﾆｭｰ部門 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ部門CD = " & Request("hidBumonCd")
	select case cfGetSearchData(xStr,xTemp,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	end select

	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰ名称 FROM M_ﾒﾆｭｰ詳細"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asDisplayMsg(99)
		exit sub
	else	
		if objRS.EOF = false then
			'データがすでに登録さている時の処理
			agintMenuCd = Request("hidMenuCd")
			call asDisplayMsg(3)
			exit sub
		end if
	end if
			
	objConn.BeginTrans	'トランザクション開始
			
	'■■■■■ M_ﾒﾆｭｰ詳細の登録 ■■■■■■■■■■■■■■■■■■■■
	xStr = "INSERT INTO M_ﾒﾆｭｰ詳細 ("
	xStr = xStr & " 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ｶﾅ名称,開始日,終了日"
	xStr = xStr & ",ﾒﾆｭｰ部門CD,商品情報,Button_Color,予約日,ﾕｰｻﾞID,更新日付"    
	xStr = xStr & ", 新消費税率区分開始日 "
	xStr = xStr & ", 消費税率区分 "
	xStr = xStr & ", 新消費税率区分 "
	xStr = xStr & ")"
	xStr = xStr & " VALUES (" & aglngKigyoCd
	xStr = xStr & "," & Request("hidGyotaiCd")
	xStr = xStr & "," & Request("hidMenuCd")
	xStr = xStr & ",'" & Request("hidMenuNm") & "'"
	xStr = xStr & ",'" & Request("hidMenuKana") & "'"
	xStr = xStr & ",'" & Request("hidStartYear") & "/" & Request("hidStartMonth") & "/" & Request("hidStartDay") & "'"
	if Request("hidEndYear") = "" then
		xStr = xStr & ",'9999/99/99'"
	else
		xStr = xStr & ",'" & Request("hidEndYear") & "/" & Request("hidEndMonth") & "/" & Request("hidEndDay") & "'"
	end if
	xStr = xStr & "," & Request("hidBumonCd")
	xStr = xStr & ",'" & Request("hidItemData") & "'"
	xStr = xStr & ",'" & Request("hidButtonColor") & "'"
	if Request("hidYoyakuYear") = "" then
		xStr = xStr & ",'9999/99/99'"
	else
		xStr = xStr & ",'" & Request("hidYoyakuYear") & "/" & Request("hidYoyakuMonth") & "/" & Request("hidYoyakuDay") & "'"
	end if
	xStr = xStr & ",'" & Session("LogonID") & "'"
	xStr = xStr & ",'" & cfSetDatetime() & "' "    
	xStr = xStr & ", '" & Request("hidNewTaxStartDateYear") & "/" & Request("hidNewTaxStartDateMonth") & "/" & Request("hidNewTaxStartDateDay") & "'"
	xStr = xStr & ", " & Request("hidTaxKubun")
	xStr = xStr & ", " & Request("hidNewTaxKubun")
	xStr = xStr & " )"

			
	objConn.EXECUTE xStr

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call csOutputLogTxt(err.number, "asTourokuHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
        objConn.RollbackTrans 'ロールバック
		exit sub
	else
		call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
			

	'登録/更新共通部
	if afDelIns(1)=false then	
		call asDisplayMsg(agintMsgFlg)
		objConn.RollbackTrans 'ロールバック
		exit sub
	end if

	objConn.CommitTrans 'コミット

	call asDisplayMsg(4)
		
End sub
%>
<%
function afDelIns(apInsFlg)
'************************************************************************
'*  関数名　　: afDelIns
'*  版数　　　: 001
'*  機能概要　: 共通データ登録処理
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴  : 2007/10/10 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
on error resume next

	afDelIns = false
	agintMsgFlg = 99

	Dim apintRecCont
	Dim xIdx
	Dim xIdx2
	Dim xFlg
	Dim xCnt
	Dim xColumn
	Dim xCount          '項目数
	Dim xarySetteiCd1   '設定CD1
	Dim xarySetteiCd2   '設定CD2
	Dim xarySetteiCdS1  '設定CD1(M_ﾒﾆｭｰ登録用配列)
	Dim xarySetteiCdS2  '設定CD2(M_ﾒﾆｭｰ登録用配列)
	Dim xaryMenuCdketa  'ﾒﾆｭｰCD桁
	Dim xBaika          '売価
	Dim xGenka          '原価
	Dim xGenkaRitsu     '原価率
	Dim xNewBaika       '新売価
	Dim xNewGenka       '新原価
	Dim xNewGenkaRitsu  '新原価率
	Dim xaryMishiyo     '未使用店舗CD
	Dim xarySubMenu     'ｻﾌﾞﾒﾆｭｰ名称
	Dim xarySubMenuNum  'ｻﾌﾞﾒﾆｭｰ何項目か
	Dim xagaryColumnI   '項目1カラム名
	Dim xagaryColumnII  '項目2カラム名
	
	'■■■■■ M_ﾒﾆｭｰ価格の削除/登録 ■■■■■■■■■■■■■■■■■
	if apInsFlg <> 1 then
		xStr = "DELETE FROM M_ﾒﾆｭｰ価格"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
		xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
						
		objConn.EXECUTE xStr
	
		if err<>0 then
			call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			exit function
		else
			call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if
	
	'登録件数
	xCount = Request("hidCount1")*Request("hidCount2")
	if Request("hidCount1") = 0 then
		xCount = Request("hidCount2")
	end if
	if Request("hidCount2") = 0 then
		xCount = Request("hidCount1")
	end if
	if xCount = 0 then
		xCount=1
	end if
			
	'登録配列作成
	if Request("hidCount1") <> 0 then
		xarySetteiCd1 = Split(Request("hidSetteiCd1"),",",xCount)
		xarySetteiCdS1 = Split(Request("hidSetteiCd1"),",",xCount)
		for	xIdx = 0 to xCount-1
			if xarySetteiCd1(xIdx) = 0 then
				xarySetteiCdS1(xIdx) = ""
			end if
		next
	else
		redim xarySetteiCd1(0)
		redim xarySetteiCdS1(0)
		xarySetteiCd1(0)=0
		xarySetteiCdS1(0)=""
	end if
	if Request("hidCount2") <> 0 then
		xarySetteiCd2 = Split(Request("hidSetteiCd2"),",",xCount)
		xarySetteiCdS2 = Split(Request("hidSetteiCd2"),",",xCount)
		for	xIdx = 0 to xCount-1
			if xarySetteiCd2(xIdx) = 0 then
				xarySetteiCdS2(xIdx) = ""
			end if
		next
	else
		redim xarySetteiCd2(0)
		redim xarySetteiCdS2(0)
		xarySetteiCd2(0)=0
		xarySetteiCdS2(0)=""
	end if
	'設定CD配列の再形成
	if Request("hidCount1") = "0" and  Request("hidCount2") <> "0" then
		redim xarySetteiCd1(Request("hidCount2")-1)
		redim xarySetteiCdS1(Request("hidCount2")-1)
		for	xIdx = 0 to Request("hidCount2")-1
			xarySetteiCd1(xIdx) = 0
			xarySetteiCdS1(xIdx) = ""
		next
	end if
	if Request("hidCount1") <> "0" and  Request("hidCount2") = "0" then
		redim xarySetteiCd2(Request("hidCount1")-1)
		redim xarySetteiCdS2(Request("hidCount1")-1)
		for	xIdx = 0 to Request("hidCount1")-1
			xarySetteiCd2(xIdx) = 0
			xarySetteiCdS2(xIdx) = ""
		next
	end if
	
	for	xIdx = 0 to xCount-1
		'項目名設定
		xBaika = "hidBaika" & xIdx                  '売価
		xGenka = "hidGenka" & xIdx                  '原価
		xGenkaRitsu = "hidGenkaRitsu" & xIdx        '原価率
		xNewBaika = "hidNewBaika" & xIdx            '新売価
		xNewGenka = "hidNewGenka" & xIdx            '新原価
		xNewGenkaRitsu = "hidNewGenkaRitsu" & xIdx  '新原価率
				
		if Request(xBaika) <> "" then
			xStr = "INSERT INTO M_ﾒﾆｭｰ価格 ("
			xStr = xStr & " 企業CD,業態CD,ﾒﾆｭｰCD,設定CD1,設定CD2"
			xStr = xStr & ",売価,原価,原価率,消費税区分"
			if Request(xNewBaika) <> "" then
				xStr = xStr & ",新売価,新原価,新原価率,新消費税区分"
			end if
			xStr = xStr & ",ﾕｰｻﾞID,更新日付)"
			xStr = xStr & " VALUES (" & aglngKigyoCd
			xStr = xStr & "," & Request("hidGyotaiCd")
			xStr = xStr & "," & Request("hidMenuCd")
			if Request("hidCount1") <> 0 then
				xStr = xStr & "," & xarySetteiCd1(xIdx)
			else
				xStr = xStr & ",0"
			end if
			if Request("hidCount2") <> 0 then
				xStr = xStr & "," & xarySetteiCd2(xIdx)
			else
				xStr = xStr & ",0"
			end if
			xStr = xStr & "," & Request(xBaika)
			xStr = xStr & "," & Request(xGenka)
			xStr = xStr & "," & Request(xGenkaRitsu)
			xStr = xStr & "," & Request("hidZeiKubun")
			if Request(xNewBaika) <> "" then
				xStr = xStr & "," & Request(xNewBaika)
				xStr = xStr & "," & Request(xNewGenka)
				xStr = xStr & "," & Request(xNewGenkaRitsu)
				xStr = xStr & "," & Request("hidNewZeiKubun")
			end if
			xStr = xStr & ",'" & Session("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDatetime() & "')"
									
			objConn.EXECUTE xStr
									
			if err<>0 then
				call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				exit function
			else
				call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
					
		end if
	next
			
	if CStr(Request("hidMishiyoCount")) <> "" then
		'■■■■■ M_店舗未使用ﾒﾆｭｰの削除/登録 ■■■■■■■■■■■■■■■■■
		xStr = "DELETE FROM M_店舗未使用ﾒﾆｭｰ"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD =" & Request("hidGyotaiCd") & ")"
		xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
							
		objConn.EXECUTE xStr
	
		if err<>0 then
			call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			exit function
		else
			call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	
		for	xIdx = 0 to CInt(Request("hidMishiyoCount")) - 1
			'項目名設定
			xaryMishiyo = Split(Request("hidMishiyoData"),",",Request("hidMishiyoCount"))
						
			xStr = "INSERT INTO M_店舗未使用ﾒﾆｭｰ ("
			xStr = xStr & " 企業CD,店舗CD,ﾒﾆｭｰCD"
			xStr = xStr & ",ﾕｰｻﾞID,更新日付)"
			xStr = xStr & " VALUES (" & aglngKigyoCd
			xStr = xStr & "," & xaryMishiyo(xIdx)
			xStr = xStr & "," & Request("hidMenuCd")
			xStr = xStr & ",'" & Session("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDatetime() & "')"
											
			objConn.EXECUTE xStr
											
			if err<>0 then
				call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				exit function
			else
				call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if

		next
	end if
			
	'■■■■■ M_ｻﾌﾞﾒﾆｭｰの削除/登録 ■■■■■■■■■■■■■■■■■
	xarySubMenu = Split(Request("hidSubMenu"),",",Request("hidSubMenuAllCnt"))
	xarySubMenuNum = Split(Request("hidSubMenuNum"),",",Request("hidSubMenuAllCnt"))			
			
	for	xIdx = 0 to xCount-1 '項目数だけループ
		xBaika = "hidBaika" & xIdx '売価
		'売価の入力があるときのみ更新有
		if Request(xBaika) <> "" then
			xFlg = 0
			for	xIdx2 = 0 to Request("hidSubMenuAllCnt") - 1
				if CInt(xarySubMenuNum(xIdx2)) = xIdx then
					xFlg = 1
				end	if			
			next
				
			if xFlg = 1 then
				if apInsFlg <> 1 then
					xStr = "DELETE FROM M_ｻﾌﾞﾒﾆｭｰ"
					xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
					xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
					xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
					xStr = xStr & " AND 設定CD1 = " & xarySetteiCd1(xIdx)
					xStr = xStr & " AND 設定CD2 = " & xarySetteiCd2(xIdx)
									
					objConn.EXECUTE xStr
	
					if err<>0 then
						call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
						call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						exit function
					else
						call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					end if
				end if
						
				for	xIdx2 = 0 to Request("hidSubMenuAllCnt") - 1
					if CInt(xarySubMenuNum(xIdx2)) = xIdx  and xarySubMenu(xIdx2) <> "NODATA" then
							
						xStr = "INSERT INTO M_ｻﾌﾞﾒﾆｭｰ ("
						xStr = xStr & " 企業CD,業態CD,ﾒﾆｭｰCD,設定CD1,設定CD2"
						xStr = xStr & ",ｻﾌﾞﾒﾆｭｰ名称,ﾕｰｻﾞID,更新日付)"
						xStr = xStr & " VALUES (" & aglngKigyoCd
						xStr = xStr & "," & Request("hidGyotaiCd")
						xStr = xStr & "," & Request("hidMenuCd")
						xStr = xStr & "," & xarySetteiCd1(xIdx)
						xStr = xStr & "," & xarySetteiCd2(xIdx)
						xStr = xStr & ",'" & xarySubMenu(xIdx2) & "'"
						xStr = xStr & ",'" & Session("LogonID") & "'"
						xStr = xStr & ",'" & cfSetDatetime() & "')"
														
						objConn.EXECUTE xStr
														
						if err<>0 then
							call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
							call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
							exit function
						else
							call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
						end if
								
					end if
				next				

			end if
		else
		'売価等入力あり⇒入力なしにされた場合
		'既存ｻﾌﾞﾒﾆｭｰデータは消去される
			if apInsFlg <> 1 then
				xStr = "DELETE FROM M_ｻﾌﾞﾒﾆｭｰ"
				xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
				xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
				xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
				xStr = xStr & " AND 設定CD1 = " & xarySetteiCd1(xIdx)
				xStr = xStr & " AND 設定CD2 = " & xarySetteiCd2(xIdx)
									
				objConn.EXECUTE xStr
	
				if err<>0 then
					call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
					call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					exit function
				else
					call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			end if
		end if
	next

	'■■■■■ M_ﾒﾆｭｰの更新 ■■■■■■■■■■■■■■■■■■■■■■
	'ﾒﾆｭｰ名称作成(ﾒﾆｭｰ名称に、項目1,2(サイズ・生地)の略称をつける)
	xaryMenuCdketa = Split(Request("hidMenuCdKeta"),",",2)
	if Request("hidCount1") <> "0" then
		if Request("hidColumnIs") = "" then
			redim xagaryColumnI(0)
			xagaryColumnI(0)=""
		else
			xagaryColumnI = Split(Request("hidColumnIs"),",",Request("hidCount1"))
		end if
	end if
	if Request("hidCount2") <> "0" then
		if Request("hidColumnIIs") = "" then
			redim xagaryColumnII(0)
			xagaryColumnII(0)=""
		else
			xagaryColumnII = Split(Request("hidColumnIIs"),",",Request("hidCount2"))
		end if
	end if
	redim xaryMenuNm(xCount-1)
	if Request("hidCount1") = "0" and  Request("hidCount2") = "0" then
		xaryMenuNm(0) = ""
	end if
	if Request("hidCount1") <> "0" and  Request("hidCount2") = "0" then
		xCnt = 0
		for xIdx2 = 0 to Request("hidCount1") - 1
			xaryMenuNm(xCnt) = xagaryColumnI(xIdx2)
			xCnt = xCnt + 1
		next
	end if
	if Request("hidCount1") = "0" and  Request("hidCount2") <> "0" then
		xCnt = 0
		for xIdx = 0 to Request("hidCount2") - 1
			xaryMenuNm(xCnt) = xagaryColumnII(xIdx)
			xCnt = xCnt + 1
		next
	end if
	if Request("hidCount1") <> "0" and  Request("hidCount2") <> "0" then
		xCnt = 0
		for xIdx = 0 to Request("hidCount2") - 1
			for xIdx2 = 0 to Request("hidCount1") - 1
				if xaryMenuCdketa(0) > xaryMenuCdketa(1) then
					xaryMenuNm(xCnt) = xagaryColumnI(xIdx2) & xagaryColumnII(xIdx)
				else
					xaryMenuNm(xCnt) = xagaryColumnII(xIdx) & xagaryColumnI(xIdx2)
				end if
				xCnt = xCnt + 1
			next
		next
	end if
	
	for	xIdx = 0 to xCount-1 '項目数だけループ
		
		if apInsFlg = 1 then '登録時
			xStr = "SELECT * FROM M_ﾒﾆｭｰ"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
			if xaryMenuCdketa(0) > xaryMenuCdketa(1) then
				xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd") & xarySetteiCdS1(xIdx) & xarySetteiCdS2(xIdx)
			else
				xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd") & xarySetteiCdS2(xIdx) & xarySetteiCdS1(xIdx)			
			end if								
			objConn.EXECUTE xStr,apintRecCont
	
			if err<>0 then
				call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				exit function
			end if
			if apintRecCont <> 0 then
				agintMsgFlg = 9
				exit function
			end if
						
		else '更新時
			xStr = "DELETE FROM M_ﾒﾆｭｰ"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
			if xaryMenuCdketa(0) > xaryMenuCdketa(1) then
				xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd") & xarySetteiCdS1(xIdx) & xarySetteiCdS2(xIdx)
			else
				xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd") & xarySetteiCdS2(xIdx) & xarySetteiCdS1(xIdx)			
			end if								
			objConn.EXECUTE xStr
	
			if err<>0 then
				call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				exit function
			else
				call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
		'項目名設定
		xBaika = "hidBaika" & xIdx                  '売価
		xGenka = "hidGenka" & xIdx                  '原価
		xGenkaRitsu = "hidGenkaRitsu" & xIdx        '原価率
		xNewBaika = "hidNewBaika" & xIdx            '新売価
		xNewGenka = "hidNewGenka" & xIdx            '新原価
		xNewGenkaRitsu = "hidNewGenkaRitsu" & xIdx  '新原価率
			
		if Request(xBaika) <> "" then
			xStr = "INSERT INTO M_ﾒﾆｭｰ ("
			xStr = xStr & " 企業CD,業態CD,ﾒﾆｭｰCD,ﾒﾆｭｰCDX,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,新ﾒﾆｭｰ名称,新ﾒﾆｭｰ部門CD,新ABC区分,新発注ﾘｰﾄﾞﾀｲﾑ"
			xStr = xStr & ",売価,原価,原価率,消費税区分,終了日,予約日,新予約日"
			if Request(xNewBaika) <> "" then
				xStr = xStr & ",新売価,新原価,新原価率,新消費税区分"
			end if
			xStr = xStr & ",ﾕｰｻﾞID,更新日付)"
			xStr = xStr & " VALUES (" & aglngKigyoCd
			xStr = xStr & "," & Request("hidGyotaiCd")
			if xaryMenuCdketa(0) > xaryMenuCdketa(1) then
				xStr = xStr & "," & Request("hidMenuCd") & xarySetteiCdS1(xIdx) & xarySetteiCdS2(xIdx)
				xStr = xStr & "," & Request("hidMenuCd") & xarySetteiCdS1(xIdx) & xarySetteiCdS2(xIdx)
			else
				xStr = xStr & "," & Request("hidMenuCd") & xarySetteiCdS2(xIdx) & xarySetteiCdS1(xIdx)
				xStr = xStr & "," & Request("hidMenuCd") & xarySetteiCdS2(xIdx) & xarySetteiCdS1(xIdx)			
			end if
			xStr = xStr & ",'" & Request("hidMenuNm") & " " & xaryMenuNm(xIdx) & "'"
			xStr = xStr & "," & Request("hidBumonCd")
			xStr = xStr & ",'" & Request("hidMenuNm") & " " & xaryMenuNm(xIdx) & "'"
			xStr = xStr & "," & Request("hidBumonCd")
			xStr = xStr & ",0 ,0 "
			xStr = xStr & "," & Request(xBaika)
			xStr = xStr & "," & Request(xGenka)
			xStr = xStr & "," & Request(xGenkaRitsu)
			xStr = xStr & "," & Request("hidZeiKubun")
			if Request("hidEndYear") <> "" then
				xStr = xStr & ",'" & Request("hidEndYear") & "/" & Request("hidEndMonth") & "/" & Request("hidEndDay") & "'"
			else
				xStr = xStr & ",'9999/99/99'"
			end if
			xStr = xStr & ",'" & Request("hidStartYear") & "/" & Request("hidStartMonth") & "/" & Request("hidStartDay") & "'"
			if Request("hidYoyakuYear") <> "" then
				xStr = xStr & ",'" & Request("hidYoyakuYear") & "/" & Request("hidYoyakuMonth") & "/" & Request("hidYoyakuDay") & "'"
			else
				xStr = xStr & ",'9999/99/99'"
			end if
			if Request(xNewBaika) <> "" then
				xStr = xStr & "," & Request(xNewBaika)
				xStr = xStr & "," & Request(xNewGenka)
				xStr = xStr & "," & Request(xNewGenkaRitsu)
				xStr = xStr & "," & Request("hidNewZeiKubun")
			end if
			xStr = xStr & ",'" & Session("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDatetime() & "')"
															
			objConn.EXECUTE xStr
															
			if err<>0 then
				call csOutputLogTxt(err.number, "afDelIns(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				exit function
			else
				call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if			
		end if			
	next	
	
	afDelIns = true

end function
%>
<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/05 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
Dim xIdx
Dim xCount
Dim xarySetteiCdS1   '設定CD1
Dim xarySetteiCdS2   '設定CD2
Dim xaryMenuCdketa  'ﾒﾆｭｰCD桁

on error resume next
	
	objConn.BeginTrans	'トランザクション開始

	'■■■■■ [M_ﾒﾆｭｰ詳細]削除SQL文作成 ■■■■■■■■■■■■■■■
	xStr = "DELETE FROM M_ﾒﾆｭｰ詳細"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
	xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
			
	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans 'ロールバック
		exit sub
	else
		call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'■■■■■ [M_ﾒﾆｭｰ価格]削除SQL文作成 ■■■■■■■■■■■■■■■
	xStr = "DELETE FROM M_ﾒﾆｭｰ価格"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
	xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
			
	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans 'ロールバック
		exit sub
	else
		call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'■■■■■ [M_店舗未使用ﾒﾆｭｰ]削除SQL文作成 ■■■■■■■■■■■■
	xStr = "DELETE FROM M_店舗未使用ﾒﾆｭｰ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 店舗CD IN (SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd & " AND 業態CD =" & Request("hidGyotaiCd") & ")"
	xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
			
	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans 'ロールバック
		exit sub
	else
		call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'■■■■■ [M_ｻﾌﾞﾒﾆｭｰ]削除SQL文作成 ■■■■■■■■■■■■■■■
	xStr = "DELETE FROM M_ｻﾌﾞﾒﾆｭｰ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
	xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd")
			
	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans 'ロールバック
		exit sub
	else
		call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'■■■■■ [M_ﾒﾆｭｰ]削除SQL文作成 ■■■■■■■■■■■■■■■■■
	'登録件数
	xCount = Request("hidCount1")*Request("hidCount2")
	if Request("hidCount1") = 0 then
		xCount = Request("hidCount2")
	end if
	if Request("hidCount2") = 0 then
		xCount = Request("hidCount1")
	end if
	if xCount = 0 then
		xCount=1
	end if

	'登録配列作成
	if Request("hidCount1") <> 0 then
		xarySetteiCdS1 = Split(Request("hidSetteiCd1"),",",xCount)
		for	xIdx = 0 to xCount-1
			if xarySetteiCdS1(xIdx) = 0 then
				xarySetteiCdS1(xIdx) = ""
			end if
		next
	else
		redim xarySetteiCdS1(0)
		xarySetteiCdS1(0)=""
	end if
	if Request("hidCount2") <> 0 then
		xarySetteiCdS2 = Split(Request("hidSetteiCd2"),",",xCount)
		for	xIdx = 0 to xCount-1
			if xarySetteiCdS2(xIdx) = 0 then
				xarySetteiCdS2(xIdx) = ""
			end if
		next
	else
		redim xarySetteiCdS2(0)
		xarySetteiCdS2(0)=""
	end if
	
	'設定CD配列の再形成
	if Request("hidCount1") = "0" and  Request("hidCount2") <> "0" then
		redim xarySetteiCdS1(Request("hidCount2")-1)
		for	xIdx = 0 to Request("hidCount1")-1
			xarySetteiCdS1(xIdx) = ""
		next
	end if
	if Request("hidCount1") <> "0" and  Request("hidCount2") = "0" then
		redim xarySetteiCdS2(Request("hidCount1")-1)
		for	xIdx = 0 to Request("hidCount2")-1
			xarySetteiCdS2(xIdx) = ""
		next
	end if
	
	xaryMenuCdketa = Split(Request("hidMenuCdKeta"),",",2)
	
	for	xIdx = 0 to xCount-1 '項目数だけループ
			
		xStr = "DELETE FROM M_ﾒﾆｭｰ"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND 業態CD = " & Request("hidGyotaiCd")
		if xaryMenuCdketa(0) > xaryMenuCdketa(1) then
			xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd") & xarySetteiCdS1(xIdx) & xarySetteiCdS2(xIdx)
		else
			xStr = xStr & " AND ﾒﾆｭｰCD = " & Request("hidMenuCd") & xarySetteiCdS2(xIdx) & xarySetteiCdS1(xIdx)			
		end if
										
		objConn.EXECUTE xStr
	
		if err<>0 then
			call csOutputLogTxt(err.number, "asDelHTML(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans 'ロールバック
			exit sub
		else
			call csInsLog(1,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
						
	next	
	
	objConn.CommitTrans 'コミット
	
	call asDisplayMsg(5)
	
End sub
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "業態コード「" & agintGyotaiCd & "」は、他のユーザによりデータが削除されています"
	case 2
		apstrMsg = "メニューコード「" & agintMenuCd & "」は、他のユーザによりデータが削除されています"
	case 3
		apstrMsg = "メニューコード「" & agintMenuCd & "」は登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "メニュー部門マスタが登録されていません"
	case 8
		apstrMsg = "メニューデータが登録されていません"
	case 9
		apstrMsg = "メニューコード「" & agintMenuCd & "」は重複しています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
<%
	if apintMsgCd = 3 or apintMsgCd = 9 or apintMsgCd = 10 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
                <% if Request("hidPhase") = 8 then %>
					<input type="hidden" name="hidPhase" value="3">
				<% else %>
					<input type="hidden" name="hidPhase" value="1">
				<% end if %>
					<input type="hidden" name="hidGyotaiCd" value="<% = agintGyotaiCd %>">
					<input type="hidden" name="hidBumonCd" value="<% = agintBumonCd %>">
					<input type="hidden" name="hidGroupCd" value="<% = agintGroupCd %>">
					<input type="hidden" name="hidMenuCd" value="<% = agintMenuCd %>">
					<input type="hidden" name="hidMenuNm" value="<% = agstrMenuNm %>">
					<input type="hidden" name="hidMenuKana" value="<% = agstrKanaNm %>">
					<input type="hidden" name="hidStartYear" value="<% = Request("hidStartYear") %>">
					<input type="hidden" name="hidStartMonth" value="<% = Request("hidStartMonth") %>">
					<input type="hidden" name="hidStartDay" value="<% = Request("hidStartDay") %>">
					<input type="hidden" name="hidEndYear" value="<% = Request("hidEndYear") %>">
					<input type="hidden" name="hidEndMonth" value="<% = Request("hidEndMonth") %>">
					<input type="hidden" name="hidEndDay" value="<% = Request("hidEndDay") %>">
					<input type="hidden" name="hidItemData" value="<% = Request("hidItemData") %>">
					<input type="hidden" name="hidButtonColor" value="<% = Request("hidButtonColor") %>">
					<input type="hidden" name="hidYoyakuYear" value="<% = Request("hidYoyakuYear") %>">
					<input type="hidden" name="hidYoyakuMonth" value="<% = Request("hidYoyakuMonth") %>">
					<input type="hidden" name="hidYoyakuDay" value="<% = Request("hidYoyakuDay") %>">
					<input type="hidden" name="hidCount1" value="<%=Request("hidCount1")%>">
					<input type="hidden" name="hidCount2" value="<%=Request("hidCount2")%>">
					<input type="hidden" name="hidSetteiCd1" value="<%=Request("hidSetteiCd1")%>">
					<input type="hidden" name="hidSetteiCd2" value="<%=Request("hidSetteiCd2")%>">
					<input type="hidden" name="hidMenuCdKeta" value="<%=Request("hidMenuCdKeta")%>">
					<input type="hidden" name="hidMishiyoData" value="<%=Request("hidMishiyoData")%>">
					<input type="hidden" name="hidMishiyoCount" value="<%=Request("hidMishiyoCount")%>">
					<input type="hidden" name="hidSubMenu" value="<%=Request("hidSubMenu")%>">
					<input type="hidden" name="hidSubMenuNum" value="<%=Request("hidSubMenuNum")%>">
					<input type="hidden" name="hidSubMenuAllCnt" value="<%=Request("hidSubMenuAllCnt")%>"> 	
					<input type="hidden" name="hidMishiyoNm" value="<%=Request("hidMishiyoNm")%>">
					<input type="hidden" name="hidAllCount" value="<%=Request("hidAllCount")%>">
					<input type="hidden" name="hidCopyData" value="<%=Request("hidCopyData")%>">
					<input type="hidden" name="hidColumnIs" value="<%=Request("hidColumnIs")%>">
					<input type="hidden" name="hidColumnIIs" value="<%=Request("hidColumnIIs")%>">
					<input type="hidden" name="hidZeiKubun" value="<% = Request("hidZeiKubun") %>">
					<input type="hidden" name="hidNewZeiKubun" value="<% = Request("hidNewZeiKubun") %>">
					<input type="hidden" name="hidNewTaxStartDateYear" value="<% cwStr(Request("selNewTaxStartDate_Y")) %>">
					<input type="hidden" name="hidNewTaxStartDateMonth" value="<% cwStr(Request("selNewTaxStartDate_M")) %>">
					<input type="hidden" name="hidNewTaxStartDateDay" value="<% cwStr(Request("selNewTaxStartDate_D")) %>">
					<input type="hidden" name="hidTaxKubun" value="<% cwStr(Request("hidTaxKubun")) %>">
					<input type="hidden" name="hidNewTaxKubun" value="<% cwStr(Request("hidNewTaxKubun")) %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
					
				</form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>


<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
</head>

<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2009/05/14 Ver 9.5.14 新規作成  by katahira
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
Const NAME_MAXLENGTH = "50"		


	Dim aglngKigyoCd			'企業CD
	Dim agstrKigyoNm			'企業名称
	Dim aglngKeiyakuF			'契約開始日
		Dim aglngKeiyakuFY			'契約開始日(年)
		Dim aglngKeiyakuFM			'契約開始日(月)
		Dim aglngKeiyakuFD			'契約開始日(日)
	Dim aglngKeiyakuT			'契約終了日
		Dim aglngKeiyakuTY			'契約終了日(年)
		Dim aglngKeiyakuTM			'契約終了日(月)
		Dim aglngKeiyakuTD			'契約終了日(日)
	Dim agstrPostNo				'郵便番号
	Dim agstrSyamei				'社名
	Dim agstrAddress1Nm			'住所１
	Dim agstrAddress2Nm			'住所２
	Dim agstrBusyo				'部署
	Dim agstrDaihyoNm			'代表者名
	Dim agstrYakusyoku			'役職(敬称)

	Dim agstrStopKbn			'停止区分(0:稼動 1:停止)
	Dim agstrStopDt				'停止日付
		Dim agstrStopDtY			'停止日付(年)
		Dim agstrStopDtM			'停止日付(月)
		Dim agstrStopDtD			'停止日付(日)
	Dim agstrBikou				'備考
	Dim agstrSeiYoteigetu		'請求予定月：追加
	Dim agstrSeiYoteibi			'請求予定日：追加
	Dim agstrJidou				'自動引落区分：追加
	Dim aglngGinkouCd			' 取引銀行CD
	Dim aglngGinkouShitenCd		' 取引銀行支店CD
	Dim aglngYokinSyubetu		' 預金種別
	Dim aglngKouzaBangou		' 口座番号
	Dim agstrKouzaMei			' 口座名
	
	Dim agintPhase				'フェイズ
	Dim aglngUserCd				'ユーザID

	Dim xTable
	Dim xJotaiKbn
	
	Dim xDefKotei				'固定金額
	Dim xDefRitsu				'基本料率
	Dim xDefMeisai				'明細請求単価
	Dim xDefFax					'FAX請求単価
	Dim xDefShohin				'商品請求単価

	Dim apResultSyukeiKigyo		'集計企業検索結果
	Dim apSyukeiKigyoCnt		'集計企業検索件数
	Dim apstrSyukeiKigyoTbl()	'集計企業検索格納配列
	Dim apResultSyukeiTenpo		'集計店舗/営業所検索結果
	Dim apSyukeiTenpoCnt		'集計店舗/営業所検索結果件
	Dim apstrSyukeiTenpoTbl()	'集計店舗/営業所格納配列
	Dim apstrGinkouTbl()		' 銀行配列
	Dim aplngGinkouCnt
	Dim aplngGinkouResult
	Dim apstrGinkouShitenTbl()	' 支店配列
	Dim aplngGinkouShitenCnt
	Dim aplngGinkouShitenResult
	
	Dim agvalTblData()			'検索結果データ
	Dim agvalTblCnt				'検索結果データ	
	
	Dim agstrCreateDateTime

	call cfFormatNumber
	call asMain	'メイン
	
sub asMain()
	
	if not cfSessionChk then exit sub			'セッションチェック
	
	'ﾌｨｰﾙﾄﾞ項目セット
	aglngKigyoCd = Request("txtKigyoCd")	'企業CD
	aglngUserCd = Session("LogonID")		'ユーザID						
	agintPhase = Request("hidPhase")		'フェイズ設定	
	If agintPhase="" Then
		agintPhase = 99
	End If		
				
		
	'ワーク作成日時（検索用キー：初回のワーク作成時以外はPOSTデータから取得）
	agstrCreateDateTime = Request("hidDateTime")
	If agstrCreateDateTime="" Then
		agstrCreateDateTime = cfSetDatetime()
	End If		
		
	select Case agintPhase
	Case 0
		'WD_パートナー支払明細作成
		call afGetWk

		call afGetWkInfo	
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録時表示
		call asShinkiHTML		

	Case 7
	'データ削除終了
		call asSakujoHTML	
	Case 8
	'データ登録終了
		call asTourokuHTML					
	Case 9
	'データ更新終了
		call asKoushinHTML
	Case 10
	'再表示(新規)
		call afGetWkInfo
			
		agintPhase = 2
		call asShinkiHTML

	Case 11
	'再表示(更新)
		call afGetWkInfo
			
		'明細表示
			call asGetMeisai
	
	Case 99
		'初期表示時は何もしない
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************

%>

<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function asSubmit(){
//	frmKakunin.hidPhase.value = '10';
	frmKakunin.submit();
}

function ajStopDisable()
{
	if(frmKakunin.selStopKbn.value=="0"){
		frmKakunin.txtStopDtY.disabled=true;
		frmKakunin.txtStopDtM.disabled=true;
		frmKakunin.txtStopDtD.disabled=true;
		frmKakunin.txtStopDtY.value="";
		frmKakunin.txtStopDtM.value=0;
		frmKakunin.txtStopDtD.value=0;
	}else{
		frmKakunin.txtStopDtY.disabled=false;
		frmKakunin.txtStopDtM.disabled=false;
		frmKakunin.txtStopDtD.disabled=false;
	}
	
}

function afInputCheck()
{
	var xIdx;
	
	if (afChkCode(frmKakunin.txtKigyoCd,'パートナーCD',8,true,0)==false){return false};		//パートナーCDチェック

	
	if (afChkStrBlk(frmKakunin.txtKigyoNm,'名称',40,true)==false){return false};		    //名称チェック	
		

	if (afChkDate(frmKakunin.txtKeiyakuFY,frmKakunin.txtKeiyakuFM,frmKakunin.txtKeiyakuFD,'契約開始日',0)==false){return false};	//契約開始日チェック
	if (afChkDate(frmKakunin.txtKeiyakuTY,frmKakunin.txtKeiyakuTM,frmKakunin.txtKeiyakuTD,'契約終了日',1)==false){return false};	//契約終了日チェック		
		
	//契約終了日未入力時はチェックなし
	if ((frmKakunin.txtKeiyakuTY.value=='')&&(frmKakunin.txtKeiyakuTM.value==0)&&(frmKakunin.txtKeiyakuTD.value==0)){

	}else{

		//▼******契約日(開始,終了)大小比較チェック*********
		var FromYear=frmKakunin.txtKeiyakuFY.value;
		var FromMonth=frmKakunin.txtKeiyakuFM.value;
		var FromDay=frmKakunin.txtKeiyakuFD.value;
		var FromDate;
		var ToYear=frmKakunin.txtKeiyakuTY.value;
		var ToMonth=frmKakunin.txtKeiyakuTM.value;
		var ToDay=frmKakunin.txtKeiyakuTD.value;
		var ToDate;
		
		FromDate = FromYear;
		//From月のフォーマット
		if (FromMonth.length == 1){
			FromDate = FromDate + "0" + FromMonth;
		}else{
			FromDate = "" + FromDate + FromMonth;
		}
		//From日のフォーマット
		if (FromDay.length == 1){
			FromDate = FromDate + "0" + FromDay;
		}else{
			FromDate = "" + FromDate + FromDay;
		}
		ToDate = ToYear;
		//To月のフォーマット
		if (ToMonth.length == 1){
			ToDate = ToDate + "0" + ToMonth;
		}else{
			ToDate = "" + ToDate + ToMonth;
		}
		//To日のフォーマット
		if (ToDay.length == 1){
			ToDate = ToDate + "0" + ToDay;
		}else{
			ToDate = "" + ToDate + ToDay;
		}
		if (eval(FromDate) > eval(ToDate)){
			alert("日付の範囲指定が誤っています");
			frmKakunin.txtKeiyakuFY.focus();
			return false;
		}				 
		//▲******契約日(開始,終了)大小比較チェック*********

	}
	
	frmKakunin.txtKeiyakuT.value=frmKakunin.txtKeiyakuTY.value+"/"+frmKakunin.txtKeiyakuTM.value+"/"+frmKakunin.txtKeiyakuTD.value	//契約終了日
	
	if (frmKakunin.selStopKbn.value==0){
		if (afChkDate(frmKakunin.txtStopDtY,frmKakunin.txtStopDtM,frmKakunin.txtStopDtD,'停止日付',1)==false){return false};			//停止日付チェック
		frmKakunin.txtStopDt.value="/0/0"			//停止日付
	}else{

		if (afChkDate(frmKakunin.txtStopDtY,frmKakunin.txtStopDtM,frmKakunin.txtStopDtD,'停止日付',0)==false){return false};			//停止日付チェック
		frmKakunin.txtStopDt.value=frmKakunin.txtStopDtY.value+"/"+frmKakunin.txtStopDtM.value+"/"+frmKakunin.txtStopDtD.value			//停止日付
	}


	if(frmKakunin.hidJidouKbn.value == 1) {
		// 自動引落ONの場合のみチェック
		if(frmKakunin.selHikiotoshiGinkou.selectedIndex > 0) {
			// 引落銀行が選択されている場合は口座情報の入力をチェック
			if(frmKakunin.selYokinSyubetu.value == 9) {
				alert("預金種別を選択してください");
				frmKakunin.selYokinSyubetu.focus();
				return false;
			}
			if (afChkStrBlk(frmKakunin.txtKouzaBangou,'口座番号',7,true,true)==false){return false};
			if (afChkStrBlk(frmKakunin.txtKouzaMeigi ,'口座名義',50,true,false)==false){return false};
		}
	}

	if (afChkStrBlk(frmKakunin.txtPostNo,'郵便番号',8,false,true)==false){return false};	//郵便番号チェック
	if (afChkStrBlk(frmKakunin.txtSyamei,'書名',40,false)==false){return false};			//請求書名称チェック
	if (afChkStrBlk(frmKakunin.txtAddress1Nm,'住所１',50,false)==false){return false};		//住所１チェック
	if (afChkStrBlk(frmKakunin.txtAddress2Nm,'住所２',50,false)==false){return false};		//住所２チェック
	if (afChkStrBlk(frmKakunin.txtBusyo,'部署',30,false)==false){return false};				//部署チェック
	if (afChkStrBlk(frmKakunin.txtDaihyoNm,'代表者名',50,false)==false){return false};		//代表者名チェック
	if (afChkStrBlk(frmKakunin.txtYakusyoku,'役職(敬称)',30,false)==false){return false};	//役職(敬称)チェック
	if (afChkStrBlk(frmKakunin.txtBikou,'備考',50,false)==false){return false};				//備考チェック
	
	return true;
}

//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//数値チェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}

//日付チェック
function afChkDate(apCtlNmY,apCtlNmM,apCtlNmD,agstrMsg,apFlg)
{

	if(apFlg==0){
		if ((csFuncIsBlank(apCtlNmY,agstrMsg)==false)||(csFuncIsBlank(apCtlNmM,agstrMsg)==false)||(csFuncIsBlank(apCtlNmD,agstrMsg)==false)){return false;}
	}

	if (((apCtlNmY.value!='')&&(apCtlNmM.value==0)&&(apCtlNmD.value==0))||
	   ((apCtlNmY.value=='')&&(apCtlNmM.value!=0)&&(apCtlNmD.value==0))||
	   ((apCtlNmY.value=='')&&(apCtlNmM.value==0)&&(apCtlNmD.value!=0))||
	   ((apCtlNmY.value!='')&&(apCtlNmM.value!=0)&&(apCtlNmD.value==0))||
	   ((apCtlNmY.value!='')&&(apCtlNmM.value==0)&&(apCtlNmD.value!=0))||
	   ((apCtlNmY.value=='')&&(apCtlNmM.value!=0)&&(apCtlNmD.value!=0))){
		alert("日付を入力してください");apCtlNmY.focus();
		return false;
	   }
	
	if (csFuncToHankaku(apCtlNmY)==false){return false};					//全角⇒半角
	if ((apCtlNmY.value=='') || (apCtlNmM.value==0) || (apCtlNmD.value==0)){csFuncToHankaku(apCtlNmY)};		//全角⇒半角
	if (cfChgStrToNum(apCtlNmY.value)==null){alert("正しい数値を入力してください");apCtlNmY.focus();return false;}
	//日付の妥当性チェック
	if (apCtlNmY.value != ''){
		if (apCtlNmY.value.length!=4){alert("4桁で入力してください");apCtlNmY.focus();return false;}	
		if (csFuncChkDate(apCtlNmY,apCtlNmM,apCtlNmD)==false){apCtlNmM.focus();return false;}
	}
}

function afCanmaFormat(xTexNm,xFieNm,xKeta)
{	
	if (frmKakunin.elements[xTexNm].value == ''){frmKakunin.elements[xTexNm].value = 0;}
		cfFormatNumber(frmKakunin.elements[xTexNm],xKeta,0,1,false);
}


//システム明細金額クリア：追加
function afClear()
{
	// リセットなので支店も元に戻す
	frmShiten.hidGinkoCd.value = <%= aglngGinkouCd%>;
	frmShiten.hidShitenCd.value = <%= aglngGinkouShitenCd%>;
	frmShiten.hidDispMode.value = 0;
	frmShiten.hidJidouKbn.value = frmKakunin.hidJidouKbn.value;
	frmShiten.submit();
}

<% call csFuncIsCode %>
<% call csFuncChkSQL %>
<% call csFuncIsBlank %>
<% call csFuncChkLength %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
<% call csFuncChkZenkaku %>
<% call csFuncChkDate%>

//-->
</script>
<%
end sub
%>

<%
sub afGetWk()
'************************************************************************
'*  関数名　　: sub afGetWk()
'*  版数　　　: 001
'*  機能概要　: WD_パートナー支払明細作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim xStr
Dim xTemp()
   
on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	'未出荷分をWKに登録
	xStr = "INSERT INTO WD_パートナー支払明細( "
	xStr = xStr & " SESSIONID"
	xStr = xStr & ",作成日時"	
	xStr = xStr & ",パートナーCD"
	xStr = xStr & ",企業区分"
	xStr = xStr & ",企業CD"
	xStr = xStr & ",行番号"
	xStr = xStr & ",課金区分"	
	xStr = xStr & ",設定区分"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",関連企業CD"	
	xStr = xStr & ",項目名"
	xStr = xStr & ",優先順位"
	xStr = xStr & ",固定額"
	xStr = xStr & ",利率"
	xStr = xStr & ",システム明細出力ﾌﾗｸﾞ"	
	xStr = xStr & ",備考"
	xStr = xStr & ")"
		
	xStr = xStr & " SELECT"
	xStr = xStr & "'" & Session.SessionID & "'" 
	xStr = xStr & ",'" & agstrCreateDateTime & "'"	
	xStr = xStr & ",D_パートナー支払明細.パートナーCD"
	xStr = xStr & ",D_パートナー支払明細.企業区分"	
	xStr = xStr & ",D_パートナー支払明細.企業CD"
	xStr = xStr & ",D_パートナー支払明細.行番号"
	xStr = xStr & ",D_パートナー支払明細.課金区分"	
	xStr = xStr & ",D_パートナー支払明細.設定区分"
	xStr = xStr & ",D_パートナー支払明細.店舗CD"
	xStr = xStr & ",D_パートナー支払明細.関連企業CD"	
	xStr = xStr & ",D_パートナー支払明細.項目名"
	xStr = xStr & ",D_パートナー支払明細.優先順位"
	xStr = xStr & ",D_パートナー支払明細.固定額"
	xStr = xStr & ",D_パートナー支払明細.利率"
	xStr = xStr & ",D_パートナー支払明細.システム明細出力ﾌﾗｸﾞ"		
	xStr = xStr & ",D_パートナー支払明細.備考"				
	xStr = xStr & " FROM D_パートナー支払明細 "
	xStr = xStr & "WHERE "	
	xStr = xStr & " D_パートナー支払明細.パートナーCD = " & aglngKigyoCd

	objConn.execute xStr
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "afGetWk(meisai.asp)" & Err.Description & "【SQL】" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	call cfCloseDatabase

end sub
%>

<%
function afGetWkInfo()
'************************************************************************
'*  関数名　　: afGetWkInfo()
'*  版数　　　: 001
'*  機能概要　: WD_パートナー支払明細作成よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim xStr

	afGetWkInfo=false
		
	'ﾁｪｯｸ用単価取得(食材マスタ)
	xStr = " SELECT"
	xStr = xStr & " WD_パートナー支払明細.パートナーCD"
	xStr = xStr & ",WD_パートナー支払明細.企業区分"	
	xStr = xStr & ",WD_パートナー支払明細.企業CD"
	xStr = xStr & ",WD_パートナー支払明細.行番号"
	xStr = xStr & ",WD_パートナー支払明細.設定区分"
	xStr = xStr & ",WD_パートナー支払明細.店舗CD"
	xStr = xStr & ",WD_パートナー支払明細.項目名"
	xStr = xStr & ",WD_パートナー支払明細.優先順位"
	xStr = xStr & ",WD_パートナー支払明細.固定額"
	xStr = xStr & ",WD_パートナー支払明細.利率"
	xStr = xStr & ",WD_パートナー支払明細.システム明細出力ﾌﾗｸﾞ"	
	xStr = xStr & ",WD_パートナー支払明細.備考"		
'	xStr = xStr & ",CASE WHEN WD_パートナー支払明細.企業区分 = '3' THEN M_企業.企業名称 WHEN WD_パートナー支払明細.企業区分 = '2' THEN M_仕入先.仕入先名称 WHEN WD_パートナー支払明細.企業区分 = '6' THEN M_メーカー.メーカー名称 END"			
	xStr = xStr & ",CASE WHEN Isnull(D_請求.社名,'')='' THEN (CASE WHEN WD_パートナー支払明細.企業区分 = '3' THEN (CASE WHEN M_店舗.店舗名称 <> '' then M_企業.企業名称 + '【' + M_店舗.店舗名称 + '】' ELSE M_企業.企業名称 END) WHEN WD_パートナー支払明細.企業区分 = '2' THEN (CASE WHEN M_仕入先営業所.営業所名称 <> '' then M_仕入先.仕入先名称 + '【' + M_仕入先営業所.営業所名称 + '】' ELSE M_仕入先.仕入先名称 END) WHEN WD_パートナー支払明細.企業区分 = '6' THEN M_メーカー.メーカー名称 END) ELSE D_請求.社名 END"
	xStr = xStr & ",CASE WHEN WD_パートナー支払明細.設定区分 = '1' THEN '固定' WHEN WD_パートナー支払明細.設定区分 = '0' THEN '料率' ELSE '複合' END"	
	xStr = xStr & ",CASE WHEN WD_パートナー支払明細.システム明細出力ﾌﾗｸﾞ = '1' THEN '有' END"	
	xStr = xStr & ",CASE WHEN Isnull(WD_パートナー支払明細.課金区分,'0') = '0' THEN '' WHEN WD_パートナー支払明細.課金区分 = '1' THEN '受注' ELSE '商品' END"	
						
	xStr = xStr & " FROM WD_パートナー支払明細 "
	
	xStr = xStr & " LEFT JOIN M_企業 "
	xStr = xStr & " ON M_企業.企業CD = WD_パートナー支払明細.企業CD "	

	xStr = xStr & " LEFT JOIN M_仕入先 "
	xStr = xStr & " ON M_仕入先.仕入先CD = WD_パートナー支払明細.企業CD "

	xStr = xStr & " LEFT JOIN M_メーカー "
	xStr = xStr & " ON M_メーカー.ASPITメーカーCD = WD_パートナー支払明細.企業CD "

	xStr = xStr & " LEFT JOIN M_店舗 "
	xStr = xStr & " ON M_店舗.企業CD = WD_パートナー支払明細.企業CD   and M_店舗.店舗CD = WD_パートナー支払明細.店舗CD and WD_パートナー支払明細.企業区分=3 "

	xStr = xStr & " LEFT JOIN M_仕入先営業所 "
	xStr = xStr & " ON M_仕入先営業所.仕入先CD = WD_パートナー支払明細.企業CD   and M_仕入先営業所.営業所CD = WD_パートナー支払明細.店舗CD and WD_パートナー支払明細.企業区分=2 "


	xStr = xStr & " LEFT JOIN D_請求 "
	xStr = xStr & " ON D_請求.企業CD = WD_パートナー支払明細.企業CD and D_請求.企業区分 = WD_パートナー支払明細.企業区分 "
	
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"	
'	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = " & aglngKigyoCd

	
	xStr = xStr & "ORDER BY WD_パートナー支払明細.優先順位,WD_パートナー支払明細.行番号"
	
	select case cfMkArraySearchData(xStr,agvalTblCnt,agvalTblData,true)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "afGetWkInfo(meisai.asp)" & Err.Description & "【SQL】" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit function
	end select
	
	
	afGetWkInfo=true
	
end function
%>

<%
sub asGetMeisai
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	xTable="企業"
	xJotaiKbn=3

'SQL文作成
	xStr = " SELECT "
	xStr = xStr & "D_パートナー支払情報.パートナー社名, "
	xStr = xStr & "D_パートナー支払情報.契約開始日, "
	xStr = xStr & "D_パートナー支払情報.契約終了日, "
	xStr = xStr & "D_パートナー支払情報.郵便番号, "
	xStr = xStr & "D_パートナー支払情報.社名, "
	xStr = xStr & "D_パートナー支払情報.住所1, "
	xStr = xStr & "D_パートナー支払情報.住所2, "
	xStr = xStr & "D_パートナー支払情報.部署, "
	xStr = xStr & "D_パートナー支払情報.代表者名, "
	xStr = xStr & "D_パートナー支払情報.役職, "
	xStr = xStr & "D_パートナー支払情報.停止区分, "
	xStr = xStr & "D_パートナー支払情報.停止日付, "
	xStr = xStr & "D_パートナー支払情報.入金予定月, "
	xStr = xStr & "D_パートナー支払情報.入金予定日 , "
	xStr = xStr & "D_パートナー支払情報.備考 , "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN (D_パートナー支払情報.契約開始日<>'' OR "
	xStr = xStr & "D_パートナー支払情報.契約開始日<>NULL) THEN isnull(D_パートナー支払情報.支払銀行CD, "
	xStr = xStr & "0) "
	xStr = xStr & "ELSE "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN D_パートナー支払情報.支払銀行CD is null THEN D_パートナー支払情報.支払銀行CD "
	xStr = xStr & "ELSE D_パートナー支払情報.支払銀行CD "
	xStr = xStr & "END "
	xStr = xStr & "END AS 取引銀行CD , "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN (D_パートナー支払情報.契約開始日<>'' OR "
	xStr = xStr & "D_パートナー支払情報.契約開始日<>NULL) THEN isnull(D_パートナー支払情報.支払銀行支店CD, "
	xStr = xStr & "0) "
	xStr = xStr & "ELSE "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN D_パートナー支払情報.支払銀行支店CD is null THEN D_パートナー支払情報.支払銀行支店CD "
	xStr = xStr & "ELSE D_パートナー支払情報.支払銀行支店CD "
	xStr = xStr & "END "
	xStr = xStr & "END AS 取引銀行支店CD , "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN (D_パートナー支払情報.契約開始日<>'' OR "
	xStr = xStr & "D_パートナー支払情報.契約開始日<>NULL) THEN isnull(D_パートナー支払情報.預金種別, "
	xStr = xStr & "9) "
	xStr = xStr & "ELSE "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN D_パートナー支払情報.預金種別 is null THEN D_パートナー支払情報.預金種別 "
	xStr = xStr & "ELSE D_パートナー支払情報.預金種別 "
	xStr = xStr & "END "
	xStr = xStr & "END AS 預金種別 , "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN (D_パートナー支払情報.契約開始日<>'' OR "
	xStr = xStr & "D_パートナー支払情報.契約開始日<>NULL) THEN isnull(D_パートナー支払情報.口座番号, "
	xStr = xStr & "'') "
	xStr = xStr & "ELSE "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN D_パートナー支払情報.口座番号 is null THEN D_パートナー支払情報.口座番号 "
	xStr = xStr & "ELSE D_パートナー支払情報.口座番号 "
	xStr = xStr & "END "
	xStr = xStr & "END AS 口座番号 , "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN (D_パートナー支払情報.契約開始日<>'' OR "
	xStr = xStr & "D_パートナー支払情報.契約開始日<>NULL) THEN isnull(D_パートナー支払情報.口座名, "
	xStr = xStr & "'') "
	xStr = xStr & "ELSE "
	xStr = xStr & "CASE "
	xStr = xStr & "WHEN D_パートナー支払情報.口座名 is null THEN D_パートナー支払情報.口座名 "
	xStr = xStr & "ELSE D_パートナー支払情報.口座名 "
	xStr = xStr & "END "
	xStr = xStr & "END AS 口座名 "
	xStr = xStr & "FROM "
	xStr = xStr & "D_パートナー支払情報 "
	xStr = xStr & "WHERE "
	xStr = xStr & "D_パートナー支払情報.パートナーCD = " & aglngKigyoCd
	
	
	objRS.Open xStr,objConn
		
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(1)
		exit sub
	else
		
		agstrKigyoNm = objRS("パートナー社名")
		aglngKeiyakuF = objRS("契約開始日")
		if aglngKeiyakuF = "" or isnull(aglngKeiyakuF) or aglngKeiyakuF = "9999/99/99"then
			aglngKeiyakuFY = ""							'契約開始日(年)
			aglngKeiyakuFM = 0							'契約開始日(月)
			aglngKeiyakuFD = 0							'契約開始日(日)
		else
			aglngKeiyakuFY = left(aglngKeiyakuF,4)		'契約開始日(年)
			aglngKeiyakuFM = mid(aglngKeiyakuF,6,2)		'契約開始日(月)
			aglngKeiyakuFD = mid(aglngKeiyakuF,9,2)		'契約開始日(日)	
		end if
		aglngKeiyakuT = objRS("契約終了日")
		if aglngKeiyakuT = "" or isnull(aglngKeiyakuT) or aglngKeiyakuT = "9999/99/99"then
			aglngKeiyakuTY = ""							'契約終了日(年)
			aglngKeiyakuTM = 0							'契約終了日(月)
			aglngKeiyakuTD = 0							'契約終了日(日)
		else
			aglngKeiyakuTY = left(aglngKeiyakuT,4)		'契約終了日(年)
			aglngKeiyakuTM = mid(aglngKeiyakuT,6,2)		'契約終了日(月)
			aglngKeiyakuTD = mid(aglngKeiyakuT,9,2)		'契約終了日(日)
		end if
		agstrPostNo = objRS("郵便番号")
		agstrSyamei = objRS("社名")
		agstrAddress1Nm = objRS("住所1")
		agstrAddress2Nm = objRS("住所2")
		agstrBusyo = objRS("部署")
		agstrDaihyoNm = objRS("代表者名")
		agstrYakusyoku = objRS("役職")
	
		if objRS("停止区分")="" or isnull(objRS("停止区分")) then
			agstrStopKbn="0"
		else	
			agstrStopKbn = objRS("停止区分")
		end if
		agstrStopDt = objRS("停止日付") 
		if agstrStopDt = "" or isnull(agstrStopDt) or agstrStopDt = "9999/99/99"then
			agstrStopDtY = ""					'停止日付(年)
			agstrStopDtM = 0					'停止日付(月)
			agstrStopDtD = 0					'停止日付(日)
		else
			agstrStopDtY = left(agstrStopDt,4)	'停止日付(年)
			agstrStopDtM = mid(agstrStopDt,6,2)	'停止日付(月)
			agstrStopDtD = mid(agstrStopDt,9,2)	'停止日付(日)
		end if
		agstrSeiYoteigetu = objRS("入金予定月")	'追加
		agstrSeiYoteibi = objRS("入金予定日")	'追加

		agstrBikou = objRS("備考")

		aglngGinkouCd = objRS("取引銀行CD")
		aglngGinkouShitenCd = objRS("取引銀行支店CD")
		aglngYokinSyubetu = objRS("預金種別")
		aglngKouzaBangou = objRS("口座番号")
		agstrKouzaMei = objRS("口座名")

	End if	
	objRS.close
	
	if agintPhase =0 then
	else
		Call afGetDetail	
	end if


	' 銀行関係の情報を取得
	Call afGetGinkou()

	call cfCloseDatabase
	call asMeisaiHTML

end sub
%>

<%
Function afGetGinkou()
'************************************************************************
'*  関数名　　: function afGetGinkou() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の銀行、銀行支店情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
	Dim xSql
	afGetGinkou = False
	
	xSql = "select 銀行CD, 銀行名 from M_銀行 "
	xSql = xSql & " union select 0, '選択なし' from M_銀行 "
	xSql = xSql & " order by 銀行CD "
	aplngGinkouResult = cfMkArraySearchData(xSql, aplngGinkouCnt, apstrGinkouTbl, false)
	Select Case aplngGinkouResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Redim apstrGinkouTbl(1, 0)
			apstrGinkouTbl(0, 0) = 0
			apstrGinkouTbl(1, 0) = "選択なし"
		Case Else
			Call csOutputLogtxt(aplngGinkouResult, Err.Description & "：" & xSql, "Error", "gdf080")
			Call asDisplayMsg(8)
			Exit Function
	End Select

	xSql = "select 銀行CD, 銀行支店CD, 支店名 from M_銀行支店 where 銀行CD = " & aglngGinkouCd & " order by 銀行CD, 銀行支店CD "
	aplngGinkouShitenResult = cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrGinkouShitenTbl, false)
	Select Case aplngGinkouShitenResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Redim apstrGinkouShitenTbl(2, 0)
			apstrGinkouShitenTbl(0, 0) = 0
			apstrGinkouShitenTbl(1, 0) = 0
			apstrGinkouShitenTbl(2, 0) = "選択なし"
		Case Else
			Call csOutputLogtxt(aplngGinkouShitenResult, Err.Description & "：" & xSql, "Error", "gdf080")
			Call asDisplayMsg(9)
			Exit Function
	End Select

	afGetGinkou = True
	Exit Function
End Function
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名      : Sub asShinkiHTML()
'*  版数        : 001
'*  機能概要    : 新規登録時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim apstrSelected(31)	'選択用配列
	'HTML文作成
	'if (asCreateComboSQL=false) then exit sub
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if	
	
	xTable="企業"	
	xJotaiKbn=3
	

	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	
	'パートナーコードが入力されている場合
	if  Request("txtKigyoCd") = "" then
		aglngKigyoCd = ""
	else
		aglngKigyoCd = Request("txtKigyoCd")
	end if
	
	if  Request("txtKigyoNm") = "" then
		agstrKigyoNm = "" 
	else
		agstrKigyoNm = Request("txtKigyoNm")
	end if	



	Call afGetDetail

	
	' 銀行関係の情報を取得
	Call afGetGinkou()	
		
	call cfCloseDatabase
	
	call asMeisaiHTML

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
	Dim apstrEnable
		
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if

	'ヘッダー部呼び出し
	call asHTML_HEADDER
	
	'フォーマット関数呼び出し
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber
	
%>

<body onunload="asWindowClose();"
	 onload="">
	<form action="meisai.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">	
<%
	call asFiledHTML
%>
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidrdoKbn" value="<%= xJotaiKbn %>">	
		<input type="hidden" name="hidDateTime" value="<%=agstrCreateDateTime%>">
		<input type="hidden" name="hidJotaiKbn" value="<%=xJotaiKbn%>">	  
	</form>
	<form name="frmShiten" action="./iframe_ginkoshiten.asp" method="post" target="ifraGinkouShiten" onsubmit="return false;">
		<input type="hidden" name="hidGinkoCd">
		<input type="hidden" name="hidShitenCd" value="<%=aglngGinkouShitenCd%>">
		<input type="hidden" name="hidDispMode" value="0">
		<input type="hidden" name="hidJidouKbn" value="<%=agstrJidou%>">
	</form>
	<form action="popdefault.asp" method="post" name="frmPop" target="subWindow" onsubmit="return false">
		<input type="hidden" name="hidPopPhase">
		<input type="hidden" name="hidrdoKbn" value="<%= xJotaiKbn %>">
<%		If agintPhase ="2" Then %>
		<input type="hidden" name="hidCd" value="0">
<%		Else %>
		<input type="hidden" name="hidCd" value="<%= aglngKigyoCd %>">
<%		End If %>		

		<input type="hidden" name="hidMainCd">	
		<input type="hidden" name="hidLineno">	
		<input type="hidden" name="hidCreateDateTime">					
	</form>
</body>
</html>
<%
End sub
%>

<%
sub asFiledHTML()
'************************************************************************
'*  関数名　　: asFiledHTML 
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞ部HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
	'HTML作成
Dim apstrSelected()	'選択用配列
Dim i
Dim xSelect

%>
<script language="JavaScript">
<!--//
function asReloadShiten() {
	// 現在選択中の銀行CDを設定。支店CDは強制的に選択なし
	frmShiten.hidGinkoCd.value = frmKakunin.selHikiotoshiGinkou[frmKakunin.selHikiotoshiGinkou.selectedIndex].value;
	frmShiten.hidShitenCd.value = 0;
	frmShiten.hidDispMode.value = 0;
	frmShiten.hidJidouKbn.value = 1;
	// 口座情報はクリア
	frmKakunin.selYokinSyubetu.selectedIndex = 2;
	frmKakunin.txtKouzaBangou.value = "";
	frmKakunin.txtKouzaMeigi.value = "";
	frmShiten.submit();
}
function asKouzaDisable() {
	if(frmKakunin.hidJidouKbn.value == 1) {
		frmKakunin.selHikiotoshiGinkou.disabled = false;
		frmKakunin.selYokinSyubetu.disabled = false;
		frmKakunin.txtKouzaBangou.disabled = false;
		frmKakunin.txtKouzaMeigi.disabled = false;
	} else {
		frmKakunin.selHikiotoshiGinkou.disabled = true;
		frmKakunin.selYokinSyubetu.disabled = true;
		frmKakunin.txtKouzaBangou.disabled = true;
		frmKakunin.txtKouzaMeigi.disabled = true;
	}
}
//-->
</script>

	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="4" align="center"><font color="white">パートナー情報</font></td></tr>
	<tr height="27px">
		<td width="20%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">コード</font></td>
<%		If agintPhase ="2" Then %>
		<td width="34%" bgcolor="<%= GD_TABLE_FIELD %>"><label></label><input type="text" name="txtKigyoCd" value="<%= aglngKigyoCd %>" style="width:70px" maxlength="8" ></td>
<%		Else %>
		<td width="34%" bgcolor="<%= GD_TABLE_FIELD %>"><label><%= aglngKigyoCd %></label><input type="hidden" name="txtKigyoCd" value="<%= aglngKigyoCd %>"></td>
<%		End If %>
		
			
		<td width="20%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">名称</font></td>
		<td width="34%" bgcolor="<%= GD_TABLE_FIELD %>"><label></label>
			<input type="text" name="txtKigyoNm" value="<%= agstrKigyoNm %>"  style="width:100%" ></td>
	<tr>
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">契約開始日</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtKeiyakuFY" value="<%=aglngKeiyakuFY%>" onfocus="this.select();" style="HEIGHT:20px;WIDTH:40px" maxlength="4">
				年
				<select size="1" name="txtKeiyakuFM" style="WIDTH:40px">
					<% call asMakeMonth(aglngKeiyakuFM)%>
				</select>月
				<select size="1" name="txtKeiyakuFD" style="WIDTH:40px">
					<% call asMakeDate(aglngKeiyakuFD) %>
				</select>日</td>
			</td>
			<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">契約終了日</font></td>
			<td width="35%" nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtKeiyakuTY" value="<%=aglngKeiyakuTY%>" onfocus="this.select();" style="HEIGHT:20px;WIDTH:40px;" maxlength="4">
				年
				<select size="1" name="txtKeiyakuTM" style="WIDTH:40px">
					<% call asMakeMonth(aglngKeiyakuTM)%>
				</select>月
				<select size="1" name="txtKeiyakuTD" style="WIDTH:40px">
					<% call asMakeDate(aglngKeiyakuTD) %>
				</select>日　					
				<input type="hidden" name="txtKeiyakuT" value="0"></td>
			</td>
		</tr>
		<tr>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">停止区分</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selStopKbn" style="HEIGHT:22px; WIDTH:80px" onchange='ajStopDisable();'>
				<%
				redim apstrSelected(1,1) '配列削除
				apstrSelected(1,agstrStopKbn)="disabled"
				apstrSelected(0,agstrStopKbn)="selected"
				apstrSelected(1,1)=""%>
					<option value="0" <%=apstrSelected(0,0)%>>稼動中</option>
					<option value="1" <%=apstrSelected(0,1)%>>停止</option></select></td>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">停止日付</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtStopDtY" <%=apstrSelected(1,agstrStopKbn)%> value="<%=agstrStopDtY%>" onfocus="this.select();" style="HEIGHT:20px;WIDTH:40px;" maxlength="4">
				年
				<select size="1" name="txtStopDtM" <%=apstrSelected(1,agstrStopKbn)%> style="WIDTH:40px">
					<% call asMakeMonth(agstrStopDtM)%>
				</select>月
				<select size="1" name="txtStopDtD" <%=apstrSelected(1,agstrStopKbn)%> style="WIDTH:40px">
					<% call asMakeDate(agstrStopDtD) %>
				</select>日　					
				<input type="hidden" name="txtStopDt" value="0"></td>
			</td>
		</tr>
		<tr>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">支払予定月</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selSeiYoteigetu" style="HEIGHT:22px;WIDTH:80px">
<%				select case agstrSeiYoteigetu
				case "0"		%>
					<option value="0" selected>翌月</option>
					<option value="1">翌々月</option>
					<option value="2">翌々々月</option>
<%				case "1"		%>
					<option value="0">翌月</option>
					<option value="1" selected>翌々月</option>
					<option value="2">翌々々月</option>
<%				case "2"		%>
					<option value="0">翌月</option>
					<option value="1">翌々月</option>
					<option value="2" selected>翌々々月</option>
<%				end select	%>
				</select>
			</td>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">支払予定日</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selSeiYoteibi" style="HEIGHT:22px;WIDTH:50px">
<%				for i=1 to 28
					if i = cint(agstrSeiYoteibi) then	%>
						<option value="<%= i%>" selected><%= i%></option>
<%					else	%>
						<option value="<%= i%>"><%= i%></option>
<%					end if
				next
				if cint(agstrSeiYoteibi)=99 then	%>
					<option value="99" selected>月末</option>
<%				else	%>
					<option value="99">月末</option>
<%				end if	%>
				</select>日
				&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
				<input type="hidden" name="hidJidouKbn" value="1">

			</td>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">支払銀行</font></td>
			<td bgcolor="<%= GD_TABLE_FIELD %>">
				<select name="selHikiotoshiGinkou" style="width:100%"
					onchange="asReloadShiten();">
<%	For i = 0 To UBound(apstrGinkouTbl, 2) %>
<%		If CStr(apstrGinkouTbl(0, i)) = CStr(aglngGinkouCd) Then %>
					<option value="<%=apstrGinkouTbl(0, i)%>" selected><%=apstrGinkouTbl(1, i)%></option>
<%		Else %>
					<option value="<%=apstrGinkouTbl(0, i)%>"><%=apstrGinkouTbl(1, i)%></option>
<%		End If %>
<%	Next %>
				</select>
			</td>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">支払銀行支店</font></td>
			<td bgcolor="<%= GD_TABLE_FIELD %>">
				<iframe src="./iframe_ginkoshiten.asp?hidGinkoCd=<%=aglngGinkouCd%>&hidShitenCd=<%=aglngGinkouShitenCd%>&hidDispMode=0" name="ifraGinkouShiten" height="27px" scrolling="no" frameborder="0">
				</iframe>
			</td>
			<input type="hidden" name="hidShitenCd" value=<%=aglngGinkouShitenCd%>>
		</tr>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">口座情報</font></td>
			<td colspan="3" bgcolor="<%= GD_TABLE_FIELD %>">
				<label>預金種別：</label>
					<select name="selYokinSyubetu" style="width:80px">
<%	Select Case CLng(aglngYokinSyubetu) %>
<%		Case 0 %>
						<option value="0" selected>普通</option>
						<option value="1">当座</option>
						<option value="9">選択なし</option>
<%		Case 1 %>
						<option value="0">普通</option>
						<option value="1" selected>当座</option>
						<option value="9">選択なし</option>
<%		Case Else %>
						<option value="0">普通</option>
						<option value="1">当座</option>
						<option value="9" selected>選択なし</option>
<%	End Select %>
					</select>
				&nbsp;<label>口座番号：</label>
					<input type="text" name="txtKouzaBangou" style="width:80px" maxlength="7" value="<%= aglngKouzaBangou %>">
				&nbsp;<label>口座名義：</label>
					<input type="text" name="txtKouzaMeigi" style="width:220px" maxlength="50" value="<%= agstrKouzaMei %>">
			</td>
		</tr>	
		</Table><br>
	<table border="1" cellspacing="0" cellpadding="0" align="center" height="27px" width="700px">
	<tr>
		<td bgcolor="<%= GD_TABLE_TITLE %>" height="22px" colspan="4" align="center"><font color="white">宛名情報</font></td></tr>
	<tr>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">郵便番号</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtPostNo" value="<%= agstrPostNo %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:80px" maxlength="8">(例) 999-9999</td>
		<td width="15%" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">書名</font></td>
		<td width="35%" bgcolor="<%= GD_TABLE_FIELD %>">
			<input name="txtSyamei" value="<%= agstrSyamei %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="40"></td>
		<tr>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">住所１</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<input name="txtAddress1Nm" value="<%= agstrAddress1Nm %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td></tr>
		<tr>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">住所２</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtAddress2Nm" value="<%= agstrAddress2Nm %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td>       
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">部署</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtBusyo" value="<%= agstrBusyo %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:130px" maxlength="30"></td></tr>
		<tr>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">代表者名</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtDaihyoNm" value="<%= agstrDaihyoNm %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:130px" maxlength="50"></td>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">役職(敬称)</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input name="txtYakusyoku" value="<%= agstrYakusyoku %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:130px" maxlength="30"></td></tr>
		<tr>
			<td bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">備考</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="3">
				<input name="txtBikou" value="<%= agstrBikou %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td></tr>				
	</Table>

	<br>
	
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
<%		If agintPhase ="2" Then %>
		<td align="center">
			<input type="button" value="登録" name="btnTouroku" style="HEIGHT:25px;WIDTH:110px" onclick="if(parent.fraMeisai.afInputCheck()){frmKakunin.hidPhase.value=8;frmKakunin.action='kakunin.asp';parent.fraMeisai.frmKakunin.submit();}"></td>
<%		Else %>
		<td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" onclick="if(parent.fraMeisai.afInputCheck()){frmKakunin.hidPhase.value=9;frmKakunin.action='kakunin.asp';parent.fraMeisai.frmKakunin.submit();}"></td>
		<td align="center">
			<input type="button" value="削除" name="btnSakujo"  style="HEIGHT:25px;WIDTH:110px" onclick="frmKakunin.hidPhase.value=7;frmKakunin.action='kakunin.asp';parent.fraMeisai.frmKakunin.submit();"></td>				
<%		End If %>		

		<td align="center">
			<input type="button" value="入力リセット" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1"
			onclick="frmKakunin.reset();ajStopDisable();afClear();"></td>
		<td align="right">	
			<input type="button" value="明細追加" name="btnTenpo" style="HEIGHT:25px;WIDTH:110px" onclick="frmPop.hidPopPhase.value=0;frmPop.hidCreateDateTime.value='<% = agstrCreateDateTime %>';asOpenMenuCopySubWin();"></td>
	</table>


	<br>

	
	<table width="700px" border="0" height="" align="center">
	
	<tr ><td>
		<div id="Layer_Bottom" style="width:100%; height:253px; overflow-y:auto;">	
		<table id="Meisaitbl"  ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" width="700px"　height="100px">
			<tr height="22px"  align="center">
				<td width="50px" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">区分</font></td>
				<td width="60px" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">ｺｰﾄﾞ</font></td>
				<td width="200px"  bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">名称</font></td>
				<td width="30px" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">課金<br>区分</font></td>				
				<td width="30px" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">支払<br>区分</font></td>
				<td width="80px"  bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">固定<br>金額</font></td>
				<td width="60px"  bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">料率</font></td>							
				<td width="160px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">項目</font></td>
				<td width="30px" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">優先<br>順位</font></td>
				<td width="30px" nowrap bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">明細<br>表示</font></td>															
			</tr>
<%
	dim agintI
	dim agstrKbnmeisho

	agintI=0	'初期化
	agstrKbnmeisho = ""
	
	Do until agintI = agvalTblCnt	

		if  agvalTblData(1,agintI) = "0" then
			agstrKbnmeisho = ""
		end if 	
		if  agvalTblData(1,agintI) = "2" then
			agstrKbnmeisho = "仕入先"
		end if 
		if  agvalTblData(1,agintI) = "3" then
			agstrKbnmeisho = "企業"
		end if 
		if  agvalTblData(1,agintI) = "6" then
			agstrKbnmeisho = "メーカー"
		end if 		

	
%>				
				<tr width="100%" height="22px"  align="center">
					<td width="50px" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white"><% = agstrKbnmeisho %></font></td>
<%
		if  agvalTblData(1,agintI) = "0" then
%>					
					<td width="60px" align="right"  bgcolor="<%= GD_TABLE_FIELD %>"><a href="javascript:frmPop.hidPopPhase.value=1;frmPop.hidMainCd.value=<% = agvalTblData(2,agintI) %>;frmPop.hidLineno.value=<% = agvalTblData(3,agintI) %>;frmPop.hidCreateDateTime.value='<% = agstrCreateDateTime %>';asOpenMenuCopySubWin();">未設定</a></td>
					<td width="200px"  align="left"  bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td>					
<%
		else
%>	
					<td width="60px" align="right"  bgcolor="<%= GD_TABLE_FIELD %>"><a href="javascript:frmPop.hidPopPhase.value=1;frmPop.hidMainCd.value=<% = agvalTblData(2,agintI) %>;frmPop.hidLineno.value=<% = agvalTblData(3,agintI) %>;frmPop.hidCreateDateTime.value='<% = agstrCreateDateTime %>';asOpenMenuCopySubWin();"><% = agvalTblData(2,agintI) %></a></td>
					<td width="200px"  align="left"  bgcolor="<%= GD_TABLE_FIELD %>"><a href="javascript:frmPop.hidPopPhase.value=1;frmPop.hidMainCd.value=<% = agvalTblData(2,agintI) %>;frmPop.hidLineno.value=<% = agvalTblData(3,agintI) %>;frmPop.hidCreateDateTime.value='<% = agstrCreateDateTime %>';asOpenMenuCopySubWin();"><% = agvalTblData(12,agintI) %></a></td>
<%
		end if
%>	

<%
		if  Isnull(agvalTblData(15,agintI)) or agvalTblData(15,agintI) = "" then
%>					
					<td width="30px" align="center"  bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td>
<%
		else
%>	
					<td width="30px" align="center"  bgcolor="<%= GD_TABLE_FIELD %>"><% = agvalTblData(15,agintI) %></td>
<%
		end if
%>				
					<td width="30px" align="center"  bgcolor="<%= GD_TABLE_FIELD %>"><% = agvalTblData(13,agintI) %></td>	
					<td width="80px" align="right"  bgcolor="<%= GD_TABLE_FIELD %>"><% = agvalTblData(8,agintI) %></td>
					<td width="60px" align="right"  bgcolor="<%= GD_TABLE_FIELD %>"><% = FormatNumber( agvalTblData(9,agintI),2,-1,0,-1)%></td>							
<%
		if  Isnull(agvalTblData(6,agintI)) or agvalTblData(6,agintI) = "" then
%>					
					<td width="160px" align="left"  bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td>
<%
		else
%>	
					<td nowrap width="160px" align="left"  bgcolor="<%= GD_TABLE_FIELD %>"><% = agvalTblData(6,agintI) %></td>
<%
		end if
%>		


<%
		if  agvalTblData(7,agintI) = "9999" then
%>					
					<td width="30px"align="center"  bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td>
<%
		else
%>	
					<td width="30px"align="center"  bgcolor="<%= GD_TABLE_FIELD %>"><% = agvalTblData(7,agintI) %></td>
					
<%
		end if
%>						
					
					
<%
		if  Isnull(agvalTblData(14,agintI)) then
%>					
					<td width="30px"align="center"  bgcolor="<%= GD_TABLE_FIELD %>">&nbsp;</td>
<%
		else
%>	
					<td width="30px"align="center"  bgcolor="<%= GD_TABLE_FIELD %>"><% = agvalTblData(14,agintI) %></td>
					
<%
		end if
%>								
				</tr>
<%
		agintI=agintI+1
	loop
%>
				
		</table>
	
	
		</div>


	

	</td></tr>
	</table>	
		
<%
end sub
%>

<%
Sub asSakujoHTML()
'************************************************************************
'*  関数名　　: Sub asSakujoHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
'----支払情報①--------------------------------------------------------------------------	
	
	'SQL文作成
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "D_パートナー支払情報 "
	xStr = xStr & "WHERE "
	xStr = xStr & "D_パートナー支払情報.パートナーCD = " & aglngKigyoCd


	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then
	
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(1)
		exit sub

	else
		'データ削除
		xStr = "DELETE D_パートナー支払情報 "
		xStr = xStr & "WHERE "
		xStr = xStr & "D_パートナー支払情報.パートナーCD = " & aglngKigyoCd		

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			call asDisplayMsg(5)
		end if
	
	
		objRS.Close
	end if
	
'----支払明細②--------------------------------------------------------------------------		
	'SQL文作成
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "D_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & "D_パートナー支払明細.パートナーCD = " & aglngKigyoCd


	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then
	
		'データが存在しない場合処理
		'ﾒｯｾｰｼﾞ表示
'		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
'		call asDisplayMsg(1)
		exit sub

	else
		'データ削除
		xStr = "DELETE D_パートナー支払明細 "
		xStr = xStr & "WHERE "
		xStr = xStr & "D_パートナー支払明細.パートナーCD = " & aglngKigyoCd		

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			call asDisplayMsg(5)
		end if
	
	
		objRS.Close
	end if
	
	
	call asDisplayMsg(5)
	call cfCloseDatabase
End sub
%>


<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
'----支払情報①--------------------------------------------------------------------------

	'データ重複チェック
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "D_パートナー支払情報 "
	xStr = xStr & "WHERE "
	xStr = xStr & "D_パートナー支払情報.パートナーCD = " & aglngKigyoCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF = false then

		'重複メッセージ表示
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gdf080")
		call asDisplayMsg(7)
		call cfCloseDatabase
		exit sub

	else

		'データ登録
		xStr = "INSERT INTO D_パートナー支払情報( "
		xStr = xStr & " パートナーCD "
		xStr = xStr & " ,パートナー社名 "
		xStr = xStr & " ,契約開始日 "		
		xStr = xStr & " ,契約終了日 "
		xStr = xStr & " ,郵便番号 "
		xStr = xStr & " ,社名 "
		xStr = xStr & " ,住所1 "
		xStr = xStr & " ,住所2 "
		xStr = xStr & " ,部署 "
		xStr = xStr & " ,代表者名 "		
		xStr = xStr & " ,役職 "		
		xStr = xStr & " ,停止区分 "
		xStr = xStr & " ,停止日付 "
		xStr = xStr & " ,入金予定月 "
		xStr = xStr & " ,入金予定日 "
		xStr = xStr & " ,備考 "
		xStr = xStr & " ,支払銀行CD "
		xStr = xStr & " ,預金種別 "
		xStr = xStr & " ,口座番号 "
		xStr = xStr & " ,口座名 "								
		xStr = xStr & " ,支払銀行支店CD "
		
		xStr = xStr & " ,ﾕｰｻﾞID "
		xStr = xStr & " ,更新日付 "
		xStr = xStr & " ) "
		
		xStr = xStr & " VALUES( "
		
		xStr = xStr & Request("txtKigyoCd")
		xStr = xStr & ",'" & Request("txtKigyoNm") & "'"
		
		xStr = xStr & ",'" & Format(Request("txtKeiyakuFY") & "/" & Request("txtKeiyakuFM") & "/" & Request("txtKeiyakuFD"),"yyyy/mm/dd") & "'"		
		
		if Request("txtKeiyakuT") = "" or isnull(Request("txtKeiyakuT")) or Request("txtKeiyakuT") = "/0/0"then
			xStr = xStr & ",'9999/99/99'"		
		else
			xStr = xStr & ",'" & Format(Request("txtKeiyakuT"),"yyyy/mm/dd") & "'"
		end if
		xStr = xStr & ",'" & Request("txtPostNo") & "'"
		xStr = xStr & ",'" & Request("txtSyamei") & "'"
		xStr = xStr & ",'" & Request("txtAddress1Nm") & "'"
		xStr = xStr & ",'" & Request("txtAddress2Nm") & "'"
		xStr = xStr & ",'" & Request("txtBusyo") & "'"
		xStr = xStr & ",'" & Request("txtDaihyoNm") & "'"
		xStr = xStr & ",'" & Request("txtYakusyoku") & "'"

		xStr = xStr & ",'" & Request("selStopKbn") & "'"
		if Request("txtStopDt") = "" or isnull(Request("txtStopDt")) or Request("txtStopDt") = "/0/0"then
			xStr = xStr & ",'9999/99/99'"
		else
			xStr = xStr & ",'" & Format(Request("txtStopDt"),"yyyy/mm/dd") & "'"
		end if
		xStr = xStr & "," & Request("selSeiYoteigetu") & ""		'追加
		xStr = xStr & "," & Request("selSeiYoteibi") & ""		'追加

		xStr = xStr & ",'" & Request("txtBikou") & "'" 
		
'		If CStr(Request("hidJidouKbn")) = "1" Then
			' 自動引落がチェックされている場合のみ更新実行
			If CStr(Request("selHikiotoshiGinkou")) <> "0" And Request("selHikiotoshiGinkou") <> "" THen
				xStr = xStr & " ," & Request("selHikiotoshiGinkou") & " "
				xStr = xStr & " ," & Request("selYokinSyubetu") & " "
				xStr = xStr & " ,'" & Request("txtKouzaBangou") & "' "
				xStr = xStr & " ,'" & Request("txtKouzaMeigi") & "' "
			Else
				xStr = xStr & ",0,0,'', ''"
			End If

			If CStr(Request("hidShitenCd")) <> "0" And Request("hidShitenCd") <> "" Then
				xStr = xStr & "," & Request("hidShitenCd") & ""
			Else
				xStr = xStr & ",0"
			End If
'		End If		
		
		
		xStr = xStr & ",'" & aglngUserCd & "'"
		xStr = xStr & ",'" & cfSetDatetime() & "'"
		xStr = xStr & ")"

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			call asDisplayMsg(4)
		end if

		objRS.Close


	end if
	

'----明細情報②--------------------------------------------------------------------------
	'データチェック
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "D_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & "D_パートナー支払明細.パートナーCD = " & aglngKigyoCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF = false then

		'登録前に既存の明細データを削除
		'データ削除
		xStr = "DELETE D_パートナー支払明細 "
		xStr = xStr & "WHERE "
		xStr = xStr & "D_パートナー支払明細.パートナーCD = " & aglngKigyoCd		

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if
	
	objRS.Close
	
	'ワークデータチェック
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "WD_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
'	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = " & aglngKigyoCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF = false then

		'データが存在する場合明細データ登録
		xStr = "INSERT INTO D_パートナー支払明細( "
		xStr = xStr & " パートナーCD"
		xStr = xStr & ",企業区分"
		xStr = xStr & ",企業CD"
		xStr = xStr & ",行番号"
		xStr = xStr & ",課金区分"		
		xStr = xStr & ",設定区分"
		xStr = xStr & ",店舗CD"
		xStr = xStr & ",関連企業CD"		
		xStr = xStr & ",項目名"
		xStr = xStr & ",優先順位"
		xStr = xStr & ",固定額"
		xStr = xStr & ",利率"
		xStr = xStr & ",システム明細出力ﾌﾗｸﾞ"		
		xStr = xStr & ",備考"
		xStr = xStr & ",ﾕｰｻﾞID"		
		xStr = xStr & ",更新日付"
		xStr = xStr & ")"
		
		xStr = xStr & " SELECT"
		xStr = xStr & "'" & aglngKigyoCd & "'"	
		xStr = xStr & ",WD_パートナー支払明細.企業区分"	
		xStr = xStr & ",WD_パートナー支払明細.企業CD"
		xStr = xStr & ",WD_パートナー支払明細.行番号"
		xStr = xStr & ",WD_パートナー支払明細.課金区分"		
		xStr = xStr & ",WD_パートナー支払明細.設定区分"
		xStr = xStr & ",WD_パートナー支払明細.店舗CD"
		xStr = xStr & ",WD_パートナー支払明細.関連企業CD"		
		xStr = xStr & ",WD_パートナー支払明細.項目名"
		xStr = xStr & ",WD_パートナー支払明細.優先順位"
		xStr = xStr & ",WD_パートナー支払明細.固定額"
		xStr = xStr & ",WD_パートナー支払明細.利率"	
		xStr = xStr & ",WD_パートナー支払明細.システム明細出力ﾌﾗｸﾞ"
		xStr = xStr & ",WD_パートナー支払明細.備考"	
		xStr = xStr & ",'" & aglngUserCd & "'"					
		xStr = xStr & ",'" & cfSetDatetime() & "'"				
		xStr = xStr & " FROM WD_パートナー支払明細 "
		xStr = xStr & "WHERE "
		xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
		xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
'		xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = " & aglngKigyoCd
		
		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			call asDisplayMsg(4)
		end if

		objRS.Close
	
	end if
	
	call asDisplayMsg(4)
	call cfCloseDatabase
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
'----支払情報①--------------------------------------------------------------------------
	
	'SQL文作成
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "D_パートナー支払情報 "
	xStr = xStr & "WHERE "
	xStr = xStr & "D_パートナー支払情報.パートナーCD = " & aglngKigyoCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(1)
		exit sub
	else
		'データ更新
		xStr = "UPDATE D_パートナー支払情報 SET "
		xStr = xStr & "パートナー社名 = '" & Request("txtKigyoNm") & "',"		
		xStr = xStr & "契約開始日 = '" & Format(Request("txtKeiyakuFY") & "/" & Request("txtKeiyakuFM") & "/" & Request("txtKeiyakuFD"),"yyyy/mm/dd") & "',"
		if Request("txtKeiyakuT") = "" or isnull(Request("txtKeiyakuT")) or Request("txtKeiyakuT") = "/0/0"then
			xStr = xStr & "契約終了日 = '9999/99/99',"
		else
			xStr = xStr & "契約終了日 = '" & Format(Request("txtKeiyakuT"),"yyyy/mm/dd") & "',"
		end if
		xStr = xStr & "郵便番号 = '" & Request("txtPostNo") & "',"
		xStr = xStr & "社名 = '" & Request("txtSyamei") & "',"
		xStr = xStr & "住所1 = '" & Request("txtAddress1Nm") & "',"
		xStr = xStr & "住所2 = '" & Request("txtAddress2Nm") & "',"
		xStr = xStr & "部署 = '" & Request("txtBusyo") & "',"
		xStr = xStr & "代表者名 = '" & Request("txtDaihyoNm") & "',"
		xStr = xStr & "役職 = '" & Request("txtYakusyoku") & "',"

		xStr = xStr & "停止区分 = '" & Request("selStopKbn") & "',"
		if Request("txtStopDt") = "" or isnull(Request("txtStopDt")) or Request("txtStopDt") = "/0/0"then
			xStr = xStr & "停止日付 = '9999/99/99',"
		else
			xStr = xStr & "停止日付 = '" & Format(Request("txtStopDt"),"yyyy/mm/dd") & "',"
		end if
		xStr = xStr & "入金予定月 = " & Request("selSeiYoteigetu") & ","		'追加
		xStr = xStr & "入金予定日 = " & Request("selSeiYoteibi") & ","		'追加

		xStr = xStr & "備考 = '" & Request("txtBikou") & "'," 
		
'		If CStr(Request("hidJidouKbn")) = "1" Then
			' 自動引落がチェックされている場合のみ更新実行
			If CStr(Request("selHikiotoshiGinkou")) <> "0" And Request("selHikiotoshiGinkou") <> "" THen
				xStr = xStr & " 支払銀行CD = " & Request("selHikiotoshiGinkou") & ", "
				xStr = xStr & " 預金種別 = " & Request("selYokinSyubetu") & ", "
				xStr = xStr & " 口座番号 = '" & Request("txtKouzaBangou") & "', "
				xStr = xStr & " 口座名 = '" & Request("txtKouzaMeigi") & "', "
			Else
				xStr = xStr & " 支払銀行CD = 0, 預金種別 = 0, 口座番号 = null, 口座名 = null, "
			End If

			If CStr(Request("hidShitenCd")) <> "0" And Request("hidShitenCd") <> "" Then
				xStr = xStr & " 支払銀行支店CD = " & Request("hidShitenCd") & ", "
			Else
				xStr = xStr & " 支払銀行支店CD = 0 ,"
			End If
'		End If
		xStr = xStr & "ﾕｰｻﾞID = '" & aglngUserCd & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " WHERE D_パートナー支払情報.パートナーCD = " & aglngKigyoCd

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			call asDisplayMsg(6)
		end if

		objRS.Close
	end if
	
'----支払明細②--------------------------------------------------------------------------
	'データチェック
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "D_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & "D_パートナー支払明細.パートナーCD = " & aglngKigyoCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF = false then

		'登録前に既存の明細データを削除
		'データ削除
		xStr = "DELETE D_パートナー支払明細 "
		xStr = xStr & "WHERE "
		xStr = xStr & "D_パートナー支払明細.パートナーCD = " & aglngKigyoCd		

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
	end if
	
	objRS.Close
	
	'ワークデータチェック
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "WD_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"	
'	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = " & aglngKigyoCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF = false then

		'データが存在する場合明細データ登録
		xStr = "INSERT INTO D_パートナー支払明細( "
		xStr = xStr & " パートナーCD"
		xStr = xStr & ",企業区分"
		xStr = xStr & ",企業CD"
		xStr = xStr & ",行番号"
		xStr = xStr & ",課金区分"		
		xStr = xStr & ",設定区分"
		xStr = xStr & ",店舗CD"
		xStr = xStr & ",関連企業CD"		
		xStr = xStr & ",項目名"
		xStr = xStr & ",優先順位"
		xStr = xStr & ",固定額"
		xStr = xStr & ",利率"
		xStr = xStr & ",システム明細出力ﾌﾗｸﾞ"		
		xStr = xStr & ",備考"
		xStr = xStr & ",ﾕｰｻﾞID"		
		xStr = xStr & ",更新日付"
		xStr = xStr & ")"
		
		xStr = xStr & " SELECT"
		xStr = xStr & " WD_パートナー支払明細.パートナーCD"
		xStr = xStr & ",WD_パートナー支払明細.企業区分"	
		xStr = xStr & ",WD_パートナー支払明細.企業CD"
		xStr = xStr & ",WD_パートナー支払明細.行番号"
		xStr = xStr & ",WD_パートナー支払明細.課金区分"		
		xStr = xStr & ",WD_パートナー支払明細.設定区分"
		xStr = xStr & ",WD_パートナー支払明細.店舗CD"
		xStr = xStr & ",WD_パートナー支払明細.関連企業CD"		
		xStr = xStr & ",WD_パートナー支払明細.項目名"
		xStr = xStr & ",WD_パートナー支払明細.優先順位"
		xStr = xStr & ",WD_パートナー支払明細.固定額"
		xStr = xStr & ",WD_パートナー支払明細.利率"
		xStr = xStr & ",WD_パートナー支払明細.システム明細出力ﾌﾗｸﾞ"		
		xStr = xStr & ",WD_パートナー支払明細.備考"
		xStr = xStr & ",'" &aglngUserCd & "'"		
		xStr = xStr & ",'" & cfSetDatetime() & "'"				
		xStr = xStr & " FROM WD_パートナー支払明細 "
		xStr = xStr & "WHERE "
		xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
		xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
		xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = " & aglngKigyoCd
		
		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
'			call asDisplayMsg(6)
		end if

		objRS.Close
	
	end if	
	
	call asDisplayMsg(6)	
	call cfCloseDatabase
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
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "パートナーCD「" & aglngKigyoCd & "」は、ユーザにより<br>	データが削除されています"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "パートナーCD「" & aglngKigyoCd & "」は登録済みです"
	Case 8
		apstrMsg = "銀行マスタが登録されていません"
	Case 9
		apstrMsg = "銀行支店マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
<%
Sub asMakeMonth(asMonthValue)
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 1.0.0
'*  機能概要　: 月リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
%>
<%
	Dim asIndex

	For asIndex=0 to 12
%>
		<% if cint(asMonthValue) = cint(asIndex) Then%>
			<option value=<%=asIndex%> selected><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%else%>
			<option value=<%=asIndex%>><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%end if%>
<%
	Next
%>

<%
End Sub
%>

<%
Sub asMakeDate(asDateValue)
'************************************************************************
'*  関数名　　: Sub asMakeDate() 
'*  版数　　　: 1.0.0
'*  機能概要　: 日リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
%>
<%
	Dim asIndex

	For asIndex=0 to 31
%>
		<% if cint(asDateValue) = cint(asIndex) Then%>
			<option value=<%=asIndex%> selected><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%else%>
			<option value=<%=asIndex%>><%
				if asIndex = 0 then
					Response.Write ""
				else
					Response.Write asIndex
				end if%></option>
		<%end if%>
<%
	Next
%>

<%
End Sub
%>

<%
Function afGetDetail()
'************************************************************************
'*  関数名      : function afGetDetail() 
'*  機能概要    : 引継ぎ情報を取得
'*  引数        : 無し
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : 2009/05/14 Ver 9.5.14 新規作成  by katahira
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************

	'名称
	if  Request("txtKigyoNm") = "" then
		agstrKigyoNm = ""	
	else
		agstrKigyoNm = Request("txtKigyoNm")
	end if	

'	aglngKeiyakuF =""	
	'契約開始日(年)
	if  Request("txtKeiyakuFY") = "" then
		aglngKeiyakuFY = ""	
	else
		aglngKeiyakuFY = Request("txtKeiyakuFY")
	end if	

	'契約開始日(月)
	if  Request("txtKeiyakuFM") = "" then
		aglngKeiyakuFM = 0
	else
		aglngKeiyakuFM = Request("txtKeiyakuFM")
	end if	
	
	'契約開始日(日)
	if  Request("txtKeiyakuFD") = "" then
		aglngKeiyakuFD = 0 
	else
		aglngKeiyakuFD = Request("txtKeiyakuFD")
	end if		

'	aglngKeiyakuT = ""

	'契約終了日(年)
	if  Request("txtKeiyakuTY") = "" then
		aglngKeiyakuTY = ""	
	else
		aglngKeiyakuTY = Request("txtKeiyakuTY")
	end if	
		
	'契約終了日(月)
	if  Request("txtKeiyakuTM") = "" then
		aglngKeiyakuTM = 0
	else
		aglngKeiyakuTM = Request("txtKeiyakuTM")
	end if	
	'契約終了日(日)
	if  Request("txtKeiyakuTD") = "" then
		aglngKeiyakuTD = 0
	else
		aglngKeiyakuTD = Request("txtKeiyakuTD")
	end if						


	if  Request("selStopKbn") = "" then
		agstrStopKbn = "0"
	else
		agstrStopKbn = Request("selStopKbn")
	end if	

'	agstrStopDt = ""

	'停止日付(年)
	if  Request("txtStopDtY") = "" then
		agstrStopDtY = ""	
	else
		agstrStopDtY = Request("txtStopDtY")
	end if		
	'停止日付(月)
	if  Request("txtStopDtM") = "" then
		agstrStopDtM = 0	
	else
		agstrStopDtM = Request("txtStopDtM")
	end if		
	'停止日付(日)
	if  Request("txtStopDtD") = "" then
		agstrStopDtD = 0	
	else
		agstrStopDtD = Request("txtStopDtD")
	end if	


	if  Request("selSeiYoteigetu") = "" then
		agstrSeiYoteigetu = 0	
	else
		agstrSeiYoteigetu = Request("selSeiYoteigetu")
	end if	
	
	if  Request("selSeiYoteibi") = "" then
		agstrSeiYoteibi = 0	
	else
		agstrSeiYoteibi = Request("selSeiYoteibi")
	end if		

	if  Request("selHikiotoshiGinkou") = "" then
		aglngGinkouCd = "0"	
	else
		aglngGinkouCd = Request("selHikiotoshiGinkou")
	end if	

	if  Request("hidShitenCd") = "" then
		aglngGinkouShitenCd = "0"	
	else
		aglngGinkouShitenCd = Request("hidShitenCd")
	end if	
	
	if  Request("selYokinSyubetu") = "" then
		aglngYokinSyubetu = "0"	
	else
		aglngYokinSyubetu = Request("selYokinSyubetu")
	end if	
		
	if  Request("txtKouzaBangou") = "" then
		aglngKouzaBangou = ""	
	else
		aglngKouzaBangou = Request("txtKouzaBangou")
	end if	

	if  Request("txtKouzaMeigi") = "" then
		agstrKouzaMei = ""	
	else
		agstrKouzaMei = Request("txtKouzaMeigi")
	end if	




	if  Request("txtPostNo") = "" then
		agstrPostNo = ""
	else
		agstrPostNo = Request("txtPostNo")
	end if	
	
	if  Request("txtSyamei") = "" then
		agstrSyamei = ""
	else
		agstrSyamei = Request("txtSyamei")
	end if


	if  Request("txtAddress1Nm") = "" then
		agstrAddress1Nm = ""	
	else
		agstrAddress1Nm = Request("txtAddress1Nm")
	end if		

	if  Request("txtAddress2Nm") = "" then
		agstrAddress2Nm = ""	
	else
		agstrAddress2Nm = Request("txtAddress2Nm")
	end if	

	if  Request("txtBusyo") = "" then
		agstrBusyo = ""	
	else
		agstrBusyo = Request("txtBusyo")
	end if

	if  Request("txtDaihyoNm") = "" then
		agstrDaihyoNm = ""	
	else
		agstrDaihyoNm = Request("txtDaihyoNm")
	end if

	if  Request("txtYakusyoku") = "" then
		agstrYakusyoku = ""	
	else
		agstrYakusyoku = Request("txtYakusyoku")
	end if
	
	if  Request("txtBikou") = "" then
		agstrBikou = ""	
	else
		agstrBikou = Request("txtBikou")
	end if

End Function
%>

<script language="JavaScript">
<!--
var subWin

		function asOpenMenuCopySubWin(){

	var url	
	var option
	
	option = 'width=520,height=380,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open('','subWindow',option)
	frmPop.submit();
}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
-->
</script>

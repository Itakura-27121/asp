<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/aspitinfo.asp"-->
<%
'************************************************************************
'*  ファイル名    : meisai.asp
'*  機能概要      : 明細画面を表示
'*  備考          :
'*  更新履歴      : 2001/02/01 Ver 001 ?A???d001?A??E?e  by ????
'*				  : 2001/03/08 Ver 002 ???W???[???I?R???p?N?g??a by ?R?o
'*				  : 2003/10/31 rev 3.10.31 開店・閉店対応,ローカルＰＧ追加 by 山村
'*				  : 2007/03/30 rev 7.3.30 「FC区分」選択時の「店舗単価適用区分」の設定追加 by 飯塚
'*                : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'*                : 2011/06/02 Rev 11.6.2 緊急連絡先の桁チェックを20→100に修正  by 山村
'*                : 2013/07/03 Rev 13.7.3 M_店舗詳細の登録部修正 by tamura
'*                : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'*                : Rev 14.04.01 M_店舗仕入先選択の取引終了日を更新、   by 佐藤
'*                :             「店舗区分：配送部門」選択時、「FC区分：直営」固定で非活性にする by 佐藤
'*                : Rev 15.04.14 "店舗名称"における禁則文字種の追加 by 藤本
'*                : Rev 16.4.4   No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'*                : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*                : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*                : Rev 23.12.18 V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'*                : Rev 24.11.08 V2A9-870 勤怠締プログラム強化 by メーダーヴィ
'************************************************************************
%>
<%
'共通変数

	dim agintPhase			'ﾌｪｰｽﾞ
	dim aglngJouiCnt		'組織上位M検索結果カウント
	dim agstrJouiData()		'組織上位M検索結果格納配列
	dim aglngKaiCnt			'組織下位M検索結果カウント
	dim agstrKaiData()		'組織下位M検索結果格納配列
	dim aglngGyotaiCnt		'業態M検索結果カウント
	dim agstrGyotaiData()	'業態M検索結果格納配列
	dim aglngTikuCnt		'地区M検索結果カウント
	dim agstrTikuData()		'地区M検索結果格納配列
	dim apstrTenpoData()	'店舗M検索結果カウント
	dim aplngTenpoCnt		'店舗M検索結果格納配列
	dim agstrOwnerKigyo()	'FCオーナー
	dim aglngOwnerCnt		'FCｵｰﾅｰ件数
	dim agstrZerKigyo()		'FCｻﾞｰ
	dim aglngZerKigyoCnt	'FCｻﾞｰ件数	
	dim agblnResultFlg		'検索結果
    dim apintcnt			'カウント用	
	dim apstrLocalData()	'ローカルPG検索結果カウント
	dim aplngLocalCnt		'ローカルPG結果格納配列

'ﾌｨｰﾙﾄﾞ変数
	Dim aglngKigyoCd			'企業CD
    Dim agstrTenpoCdSin         '店舗CD(申)
	Dim aglngTenpoCd			'店舗CD
	Dim aglngJisyaCd			'自社管理店舗CD
	Dim agstrTenpoNm			'店舗名称
	Dim agstrTenpoNmSin			'店舗名称（申）
	Dim agstrTenpoKana			'店舗カナ名称
	Dim agstrTenpoKanaSin		'店舗カナ名称（申）
	Dim aglngJouiCd				'組織上位CD
	Dim aglngKaiCd				'組織下位CD
	Dim aglngGyotaiCd			'業態CD
	Dim aglngTikuCd				'地区CD
	Dim agstrTenchoNm			'店長名
	Dim agstrPostNo				'所在地郵便番号
	Dim agstrAddress1Nm			'所在地１
	Dim agstrAddress2Nm			'所在地２
	Dim agstrTelNo				'電話番号
	Dim agstrFaxNo				'FAX番号
	Dim agstrMail				'ﾒｰﾙｱﾄﾞﾚｽ
	Dim aglngTubo				'坪数
	Dim aglngSeki				'席数
	Dim agcurTintai				'賃貸料
	Dim agintTenpoKbn			'店舗区分
	Dim agintTenpoTankaTekiyoKbn '店舗単価適用区分
	Dim agintTrueFcKbn			'FC区分
	Dim agintHattyuKbn			'ﾒﾆｭｰ発注区分
	Dim agstrUserID				'ﾕｰｻﾞID
	dim aglngOwnerCd			'FCｵｰﾅｰ
	dim aglngZerKigyoCd			'FCｻﾞ-	
	dim aglngLocalCd			'LocalPG

	dim agintJidoHatyu			'自動発注区分

	dim agstrOpenDate			'開店日
	dim agstrOpenYear			'開店日(年)
	dim agstrOpenMonth			'開店日(月)
	dim agstrOpenDay			'開店日(日)

	dim agstrCloseDate			'閉店日
	dim agstrCloseYear			'開店日(年)
	dim agstrCloseMonth			'開店日(月)
	dim agstrCloseDay			'開店日(日)

	dim agstrASPITDate			'ASPIT利用開始日
	dim agstrASPITYear			'開店日(年)
	dim agstrASPITMonth			'開店日(月)
	dim agstrASPITDay			'開店日(日)

	dim agintHanei				'反映更新判定
	dim agstrhaneibtnvis		'反映更新ボタン表示
    dim agintBackflg    		'戻り判定フラグ
	dim agstrEmFaxNo			'【緊急】FAX番号
	dim agstrEmTantou			'【緊急】担当窓口
	dim agstrEmTelNo			'【緊急】電話番号
	dim agstrEmMail				'【緊急】ﾒｰﾙｱﾄﾞﾚｽ
	dim agintShinseiChk			'--- 申請あり/なし（0:なし、1:あり）
    dim agstrJidoToroku         ' お知らせテーブルへ自動登録する/しない
    dim agintReflectUpdatedFlg	'--- 反映更新ﾌﾗｸﾞ（0:未押下、1:押下済み、2:押下済み後、確認画面遷移済み）
    dim apblnKintaiJissekiFlg   '勤怠実績データあるか確認フラグ
	'メイン
	call asMain
	
sub asMain()
    
	'ﾌｨｰﾙﾄﾞ項目取得
	aglngKigyoCd = Session("WK_ComCD")

	aglngTenpoCd = Request("hidTenCd")			   '店舗CD
    agstrTenpoCdSin = Request("hidTenCdSin")	   '店舗CD(申)
    aglngJisyaCd = Request("hidJisyaCd")		   '自社管理店舗CD 

    agstrTenpoNmSin = Request("hidTenpoNmSin")	   '店舗名称（申）
	agstrTenpoNm = Request("hidTenpoNm")		   '店舗名称
    agstrTenpoKanaSin = Request("hidTenpoKanaSin") '店舗カナ名称（申）
	agstrTenpoKana = Request("hidTenpoKana")	   '店舗カナ名称

	aglngJouiCd = Request("selSosikiUeList")	'組織上位CD
	aglngKaiCd = Request("selSosikisitaList")	'組織下位CD 
	aglngGyotaiCd = Request("selGyouList")		'業態CD
	aglngTikuCd = Request("selTikuList")		'地区CD
	agstrTenchoNm = Request("hidTentyou")		'店長名
	agstrPostNo = Request("hidYubin")			'所在地郵便番号
	agstrAddress1Nm = Request("hidSyozai1")		'所在地１
	agstrAddress2Nm = Request("hidSyozai2")		'所在地２
	agstrTelNo = Request("hidDenNo")			'電話番号
	agstrFaxNo = Request("hidFaxNo")			'FAX番号
	agstrMail = Request("hidMail")				'ﾒｰﾙｱﾄﾞﾚｽ
	aglngTubo = Request("hidTubo")				'坪数
	if aglngTubo = "" then aglngTubo = 0        
	aglngSeki = Request("hidSekisu")			'席数
	if aglngSeki = "" then aglngSeki = 0        
	agcurTintai = Request("hidYatin")			'賃貸料
	if agcurTintai = "" then agcurTintai = 0        
	agintTenpoKbn = Request("selTenkubun")		'店舗区分
	agintTrueFcKbn = Request("selTrueFccd")		'FC区分
	
	if (agintTrueFcKbn = "") then
	    agintTrueFcKbn = 0
	end if	
	
	agintHattyuKbn = Request("selMenuKbn")		'ﾒﾆｭｰ発注区分
	agstrUserID = Session("LogonID")				'ﾕｰｻﾞID
	
	agintJidoHatyu = Request("selJidoHatyu")	'自動発注区分
	agintPhase = Request("hidPhase")			'フェーズ設定

    agintShinseiChk = Request("hidShinseiChk")	'申請有 
	agintHanei = Request("hidHanei")		'反映更新フラグ
    agintBackflg = Request("hidBackflg")    '戻り判定フラグ
    agstrEmFaxNo = Request("hidEmFaxNo")
    agstrEmTantou = Request("hidEmTanto")
    agstrEmTelNo = Request("hidEmTelNo")
    agstrEmMail = Request("hidEmMail")

    agstrJidoToroku = Request("hidjidotoroku")  'ASPITからのお知らせ自動登録ﾌﾗｸﾞ

	agintReflectUpdatedFlg = Request("hidReflectUpdatedFlg")  '反映更新ﾌﾗｸﾞ
	if agintReflectUpdatedFlg < "1" then
		agintReflectUpdatedFlg = "0"
	end if

	aglngLocalCd =  Request("selLocal")
	
	agintTenpoTankaTekiyoKbn = Request("selTenpoTankaTekiyoKbn")'店舗単価適用区分	
	if agintTenpoTankaTekiyoKbn = "" then
		agintTenpoTankaTekiyoKbn = 0
	end if

	aglngOwnerCd = Request("selOwner")			'FCｵｰﾅｰ
	if aglngOwnerCd = "NOSELECT" or aglngOwnerCd = "" then
		aglngOwnerCd = 0
	end if
	aglngZerKigyoCd = Request("selZerKigyo")			'FCｻﾞｰ
	if aglngZerKigyoCd = "NOSELECT" or aglngZerKigyoCd = "" then
		aglngZerKigyoCd = 0
	end if	
	
	if agintPhase = 4 or agintPhase = 3 then							'複写登録時
		agstrOpenDate = right("0000" & Request("txtOpenYear"),4) & "/" & right("00" & Request("selOpenMonth"),2) & "/" & right("00" & Request("selOpenDay"),2)
	else
		agstrOpenDate = Request("hidOpenDate")		'開店日
	end if
	
	if agstrOpenDate = "" or isnull(agstrOpenDate) or agstrOpenDate = "0000/00/00"then
		'agstrOpenDate = 0							'開店日
		agstrOpenYear = ""							'開店日(年)
		agstrOpenMonth = 0							'開店日(月)
		agstrOpenDay = 0							'開店日(日)
	else
		agstrOpenYear = left(agstrOpenDate,4)		'開店日(年)
		agstrOpenMonth = mid(agstrOpenDate,6,2)		'開店日(月)
		agstrOpenDay = mid(agstrOpenDate,9,2)		'開店日(日)
	end if
	
	if agintPhase = 4 or agintPhase = 3 then							'複写登録時
		agstrCloseDate = right("0000" & Request("txtCloseYear"),4) & "/" & right("00" & Request("selCloseMonth"),2) & "/" & right("00" & Request("selCloseDay"),2)
		if agstrCloseDate = "0000/00/00" then agstrCloseDate = ""
	else
		agstrCloseDate = Request("hidCloseDate")	'閉店日
	end if
	
	if agstrCloseDate = "" or isnull(agstrCloseDate) or agstrCloseDate = "9999/99/99"then
		'agstrCloseDate = 0							'閉店日
		agstrCloseYear = ""							'閉店日(年)
		agstrCloseMonth = 0							'閉店日(月)
		agstrCloseDay = 0							'閉店日(日)
	else
		agstrCloseYear = left(agstrCloseDate,4)		'閉店日(年)
		agstrCloseMonth = mid(agstrCloseDate,6,2)	'閉店日(月)
		agstrCloseDay = mid(agstrCloseDate,9,2)		'閉店日(日)
	end if
	
	if agintPhase = 4 or agintPhase = 3 then							'複写登録時
		agstrASPITDate = right("0000" & Request("txtASPITYear"),4) & "/" & right("00" & Request("selASPITMonth"),2) & "/" & right("00" & Request("selASPITDay"),2)
	else
		agstrASPITDate = Request("hidASPITDate")	'ASPIT利用開始日
	end if
	
	if agstrASPITDate = "" or isnull(agstrASPITDate) or agstrASPITDate = "0000/00/00"then
		'agstrASPITDate = 0							'閉店日
		agstrASPITYear = ""							'閉店日(年)
		agstrASPITMonth = 0							'閉店日(月)
		agstrASPITDay = 0							'閉店日(日)
	else
		agstrASPITYear = left(agstrASPITDate,4)		'閉店日(年)
		agstrASPITMonth = mid(agstrASPITDate,6,2)	'閉店日(月)
		agstrASPITDay = mid(agstrASPITDate,9,2)		'閉店日(日)
	end if

	'データ存在確認
	if not(afChkData()) then exit sub

	'セッションチェック
	if not cfSessionChk then exit sub
	
	select Case agintPhase
	Case 0
	'明細表示
        if not afChkKintaiJissekiData then exit sub
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
        if not afChkKintaiJissekiData then exit sub
		call asMeisaiHTML
	Case 2,3,4
	'新規登録,登録キャンセル時時表示,複写登録
		call asShinkiHTML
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
sub asHTML_Headder()
'************************************************************************
'*  関数名　　: asHTML_Headder() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTMLﾍｯﾀﾞｰ部作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/05 Ver 001 版数を001とする  by 山村
'*            : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%
	call csChgSecondListValue
%>
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	//標準関数
<%
	call csFuncIsBlank
	call csFuncIsCode
	call csFuncIsNumeric
	call csFuncToHankaku
	call csFuncChkLength
	call csFuncChkSQL
	call csFuncChkSQL_Master
	call csFuncChkZenkaku
%>

	//コードチェック
	function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
	{
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
		if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	}

	//数値チェック
	function afChkNumber(apCtlNm,agstrMsg,aglngKeta,apblnBlk)
	{
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		csFuncToHankaku(apCtlNm);											//全角⇒半角
		if (csFuncIsNumeric(apCtlNm)==false){return false};					//数値チェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
		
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
	//文字チェック（禁則文字追加分）
	function afChkStrBlk_Master(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
	{
		if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
		csFuncChkSQL_Master(apCtlNm);										//禁則文字( & , ' " < > ) 削除
		if (apblnBlk==null || apblnBlk==true){
			if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
		if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
		if (apblnZen==true){
			if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
			}
	}

	//更新データチェック
	function afChkKakunin()
	{	

		//自社管理店舗CD：コードチェック
		if (afChkCode(frmKakunin.hidJisyaCd,'自社管理店舗コード',10,false,0)==false){return false};
		//自社管理店舗CD：「0」チェック
		var JisyaKanriTenpo=frmKakunin.hidJisyaCd.value;
		var i=0;
		while (JisyaKanriTenpo.charAt(i)=="0"){
			JisyaKanriTenpo = JisyaKanriTenpo.slice(1,99)
		}
		if (JisyaKanriTenpo=="" && frmKakunin.hidJisyaCd.value!=""){
			alert("0以外の数字を入力してください。");
			frmKakunin.hidJisyaCd.focus();
			return false};
		
		if (afChkStrBlk_Master(frmKakunin.hidTenpoNm,'店舗名称',30)==false){return false};					//店舗名称チェック

        var moto = frmKakunin.hidTenpoNm.value
	    moto = new String(moto)

        // 円マーク(\)を削除
		frmKakunin.hidTenpoNm.value = moto.replace(/\\/g, "");

  		if (afChkStrBlk(frmKakunin.hidTenpoKana,'店舗ｶﾅ名称',30,true,false,true)==false){return false};			//店舗カナ名称チェック
		if (frmKakunin.selSosikiUeList.value!="NOSELECT"){							
			if (frmKakunin.selSosikisitaList.value=="NOSELECT"){
				alert("組織下位名称を選択してください");
				frmKakunin.selSosikisitaList.focus();
				return false}}																		//組織ﾁｪｯｸ
		if (afChkStrBlk(frmKakunin.hidTentyou,'店長名',20)==false){return false};					//店長名チェック
		if (afChkStrBlk(frmKakunin.hidYubin,'所在地郵便番号',8,true,true)==false){return false};		//所在地郵便番号チェック
		if (afChkStrBlk(frmKakunin.hidSyozai1,'所在地１',50)==false){return false};					//所在地１チェック
		if (afChkStrBlk(frmKakunin.hidSyozai2,'所在地２',50,false)==false){return false};			//所在地２チェック
		if (afChkStrBlk(frmKakunin.hidDenNo,'電話番号',13,true,true)==false){return false};			//電話番号チェック
		if (afChkStrBlk(frmKakunin.hidFaxNo,'FAX番号',13,false,true)==false){return false};			//FAX番号チェック

		if (afChkStrBlk(frmKakunin.hidEmFaxNo,'緊急_FAX',13,false,true)==false){return false};			//【緊急】FAX番号チェック
		if (afChkStrBlk(frmKakunin.hidEmTelNo,'緊急_電話番号',13,false,true)==false){return false};	    //【緊急】電話番号チェック
		if (afChkStrBlk(frmKakunin.hidEmTanto,'緊急_担当者',100,false)==false){return false};	                //【緊急】担当者
		if (afChkStrBlk(frmKakunin.hidEmMail,'緊急_ﾒｰﾙｱﾄﾞﾚｽ',50,false,true,true)==false){return false}; //【緊急】ﾒｰﾙｱﾄﾞﾚｽ

		if (afChkStrBlk(frmKakunin.hidMail,'メールアドレス',50,false,true,true)==false){return false};	//メールアドレスチェック
		if (afChkCode(frmKakunin.hidTubo,'坪数',5,false,0)==false){return false};						//坪数チェック
		if (afChkCode(frmKakunin.hidSekisu,'席数',5,false,0)==false){return false};					//席数チェック
		if (afChkCode(frmKakunin.hidYatin,'賃貸料',8,false,0)==false){return false};					//賃貸料チェック

//		if (frmKakunin.selTrueFccd.value=="1"&&frmKakunin.selOwner.value=="NOSELECT"&&frmKakunin.selZerKigyo.value=="NOSELECT"){	
//			alert("FC区分『FC』の場合、FCｵｰﾅｰ(ｼﾞｰ)企業もしくはFCｻﾞｰ企業のどちらかを設定してください。");
//			frmKakunin.selOwner.focus();
//			return false
//		}

		if (frmKakunin.selOwner.value!="NOSELECT"){													//同一企業ﾁｪｯｸ
			if (frmKakunin.selOwner.value==frmKakunin.selZerKigyo.value){
				alert("FCｻﾞｰ企業とFCｵｰﾅｰ(ｼﾞｰ)企業は、同一企業での登録はできません");
				frmKakunin.selOwner.focus();
				return false
			};
		};

		//開店日妥当チェック
		if (((parent.fraMeisai.document.frmKakunin.txtOpenYear.value=='')==false) || ((parent.fraMeisai.document.frmKakunin.selOpenMonth.value==0)==false) || (parent.fraMeisai.document.frmKakunin.selOpenDay.value==0)==false){
		csFuncToHankaku(frmKakunin.txtOpenYear);								//全角⇒半角
		if (csFuncIsNumeric(frmKakunin.txtOpenYear)==false){return false};		//数値チェック
		
		<% csChkDate "parent.fraMeisai.document.frmKakunin.txtOpenYear", _
					 "parent.fraMeisai.document.frmKakunin.selOpenMonth", _
					 "parent.fraMeisai.document.frmKakunin.selOpenDay" %>}
		
		//閉店日妥当チェック
		if (((parent.fraMeisai.document.frmKakunin.txtCloseYear.value=='')==false) || ((parent.fraMeisai.document.frmKakunin.selCloseMonth.value==0)==false) || (parent.fraMeisai.document.frmKakunin.selCloseDay.value==0)==false){
		csFuncToHankaku(frmKakunin.txtCloseYear);								//全角⇒半角
		if (csFuncIsNumeric(frmKakunin.txtCloseYear)==false){return false};		//数値チェック
		
		<% csChkDate "parent.fraMeisai.document.frmKakunin.txtCloseYear", _
					 "parent.fraMeisai.document.frmKakunin.selCloseMonth", _
					 "parent.fraMeisai.document.frmKakunin.selCloseDay" %>}
		//閉店日妥当チェック
/*		if (((parent.fraMeisai.document.frmKakunin.txtASPITYear.value=='')==false) || ((parent.fraMeisai.document.frmKakunin.selASPITMonth.value==0)==false) || (parent.fraMeisai.document.frmKakunin.selASPITDay.value==0)==false){
		csFuncToHankaku(frmKakunin.txtASPITYear);								//全角⇒半角
		if (csFuncIsNumeric(frmKakunin.txtASPITYear)==false){return false};		//数値チェック
*/				
		<%' csChkDate "parent.fraMeisai.document.frmKakunin.txtASPITYear", _
			'		 "parent.fraMeisai.document.frmKakunin.selASPITMonth", _
			'		 "parent.fraMeisai.document.frmKakunin.selASPITDay" %>//}
					 
		//日付大小チェック
		if (parent.fraMeisai.document.frmKakunin.txtOpenYear.value!=''){
			if (afSysDateCompare(parent.fraMeisai.document.frmKakunin.txtOpenYear,parent.fraMeisai.document.frmKakunin.selOpenMonth,parent.fraMeisai.document.frmKakunin.selOpenDay)==false){return false};
		}
/*		if (parent.fraMeisai.document.frmKakunin.txtASPITYear.value!=''){
			if (afSysDateCompare(parent.fraMeisai.document.frmKakunin.txtASPITYear,parent.fraMeisai.document.frmKakunin.selASPITMonth,parent.fraMeisai.document.frmKakunin.selASPITDay)==false){return false};
		}
*/
		return true;
	}
	
	//項目データチェック(SQLチェックのみ)(複写ボタン押下時に使用)
	function afChkAllKoumokuSql()
	{
		csFuncChkSQL(frmKakunin.hidJisyaCd);			//自社管理店舗CD
		csFuncChkSQL_Master(frmKakunin.hidTenpoNm);		//店舗名称チェック
  		csFuncChkSQL(frmKakunin.hidTenpoKana);			//店舗カナ名称チェック
		csFuncChkSQL(frmKakunin.hidTentyou);			//店長名チェック
		csFuncChkSQL(frmKakunin.hidYubin);				//所在地郵便番号チェック
		csFuncChkSQL(frmKakunin.hidSyozai1);			//所在地１チェック
		csFuncChkSQL(frmKakunin.hidSyozai2);			//所在地２チェック
		csFuncChkSQL(frmKakunin.hidDenNo);				//電話番号チェック
		csFuncChkSQL(frmKakunin.hidFaxNo);				//FAX番号チェック
		csFuncChkSQL(frmKakunin.hidEmFaxNo);			//【緊急】FAX番号チェック
		csFuncChkSQL(frmKakunin.hidEmTelNo);	  		//【緊急】電話番号チェック
		csFuncChkSQL(frmKakunin.hidEmTanto);			//【緊急】担当者
		csFuncChkSQL(frmKakunin.hidEmMail); 			//【緊急】ﾒｰﾙｱﾄﾞﾚｽ
		csFuncChkSQL(frmKakunin.hidMail);				//メールアドレスチェック
		csFuncChkSQL(frmKakunin.hidTubo);				//坪数チェック
		csFuncChkSQL(frmKakunin.hidSekisu);				//席数チェック
		csFuncChkSQL(frmKakunin.hidYatin);				//賃貸料チェック
		csFuncChkSQL(document.frmKakunin.txtOpenYear)	//開店日
		csFuncChkSQL(document.frmKakunin.txtCloseYear)	//閉店日
	}
	
		
	//新規登録＆複写登録データチェック
	function afChkShinki()
	{
		if (afChkCode(frmKakunin.hidTenCd,'店舗コード',4,1)==false){return false;}		//店舗CDチェック
		if (afChkKakunin()==false){return false;}									//その他項目チェック
		return true;
	}

	//FC区分・変更したとき
	function afPhaseFcKbn()
	{

		if (frmKakunin.selTrueFccd.value==0){
			frmKakunin.selOwner.selectedIndex=0;
			frmKakunin.selOwner.disabled=true;
			frmKakunin.selZerKigyo.selectedIndex=0;
			frmKakunin.selZerKigyo.disabled=true;
		}else{
			frmKakunin.selOwner.disabled=false;
			frmKakunin.selZerKigyo.disabled=false;
		}
	}
	function afChgFcKbn()
	{
	
		if (frmKakunin.selTrueFccd.value==0){
			//FC区分="直営"の場合、店舗単価適用区分="しない"に設定
			frmKakunin.selTenpoTankaTekiyoKbn.value = 0;
		}else{
			//FC区分="FC"の場合、店舗単価適用区分="する"に設定
			frmKakunin.selTenpoTankaTekiyoKbn.value = 1;
		}
	}
	
	//名称取得
	function afGetName()
	{
		//組織上位名称
		frmKakunin.hidJouiNm.value=frmKakunin.selSosikiUeList[frmKakunin.selSosikiUeList.selectedIndex].text;
		//組織下位名称
		frmKakunin.hidKaiNm.value=frmKakunin.selSosikisitaList[frmKakunin.selSosikisitaList.selectedIndex].text;
		//業態名称
		frmKakunin.hidGyotaiNm.value=frmKakunin.selGyouList[frmKakunin.selGyouList.selectedIndex].text;
		//地区名称
		frmKakunin.hidTikuNm.value=frmKakunin.selTikuList[frmKakunin.selTikuList.selectedIndex].text;
		//店舗区分
		frmKakunin.hidTenKbnNm.value=frmKakunin.selTenkubun[frmKakunin.selTenkubun.selectedIndex].text;
		//店舗単価適用区分
		frmKakunin.hidTenpoTankaTekiyoKbnNm.value=frmKakunin.selTenpoTankaTekiyoKbn[frmKakunin.selTenpoTankaTekiyoKbn.selectedIndex].text;
		//FC区分
		frmKakunin.hidFcKbnNm.value=frmKakunin.selTrueFccd[frmKakunin.selTrueFccd.selectedIndex].text;
		//ﾒﾆｭｰ発注区分
		frmKakunin.hidHattyuKbnNm.value=frmKakunin.selMenuKbn[frmKakunin.selMenuKbn.selectedIndex].text;
		//FCｵｰﾅｰ(ｼﾞｰ)企業
		frmKakunin.hidOwnerNm.value=frmKakunin.selOwner[frmKakunin.selOwner.selectedIndex].text;
		//FCｻﾞｰ企業
		frmKakunin.hidZerKigyoNm.value=frmKakunin.selZerKigyo[frmKakunin.selZerKigyo.selectedIndex].text;
		//ローカルシステム
		frmKakunin.hidLocalNm.value=frmKakunin.selLocal[frmKakunin.selLocal.selectedIndex].text;
	}

	//日付大小比較チェック
	function afSysDateCompare(xTaisyoYear,xTaisyoMonth,xTaisyoDay)
	{
	
		if(parent.fraMeisai.document.frmKakunin.txtCloseYear.value==""){return true;}
	
		var xYear = parent.fraMeisai.document.frmKakunin.txtCloseYear.value;
		var xMonth = parent.fraMeisai.document.frmKakunin.selCloseMonth.value;
		var xDay = parent.fraMeisai.document.frmKakunin.selCloseDay.value
		var xDate;
		var xTaisyoFrom;
			
		//Toのフォーマット
		xDate = xYear;
		if (xMonth.length == 1){
			xDate = xDate + "0" + xMonth;
		}else{
			xDate = xDate + xMonth;
		}
		if (xDay.length == 1){
			xDate = xDate + "0" + xDay;
		}else{
			xDate = xDate + xDay;
		}
			
		//Fromのフォーマット
		xTaisyoFrom = xTaisyoYear.value;
		if (xTaisyoMonth.value.length == 1){
			xTaisyoFrom = xTaisyoFrom + "0" + xTaisyoMonth.value;
		}else{
			xTaisyoFrom = xTaisyoFrom + xTaisyoMonth.value;
		}
		if (xTaisyoDay.value.length == 1){
			xTaisyoFrom = xTaisyoFrom + "0" + xTaisyoDay.value;
		}else{
			xTaisyoFrom = xTaisyoFrom + xTaisyoDay.value;
		}

		//大小比較
		if (eval(xTaisyoFrom) > eval(xDate)){
			alert("日付の範囲指定が誤っています");
			return false;
		}
			
		return true;
	}

    // 反映更新チェック
    function asHaneiFunction() 
    {
        if (confirm("反映更新処理を行いますか？")) {
            document.frmKakunin.hidTenpoNm.value = document.frmKakunin.hidTenpoNmSin.value;
            document.frmKakunin.hidTenpoKana.value = document.frmKakunin.hidTenpoKanaSin.value;
            document.frmKakunin.hidHanei.value = "1";
            //document.frmKakunin.btnHanei.style.display = "none";
            afBtnDisplay(0);
        } else {
            return false
        }
    }

    // 反映更新ボタンの表示
    function afBtnDisplay(xFlg)
    {
	    if (xFlg == "1"){
		    //--- 反映更新ボタンが押下済み、確認画面遷移済みでなければ表示する（反映更新ﾌﾌﾗｸﾞ<>2）
		    if(document.frmKakunin.hidReflectUpdatedFlg.value > "1"){		
		    }else{
			    document.frmKakunin.btnHanei.style.display = "block";	        //--- 表示
		    }
	    }else{
		    document.frmKakunin.btnHanei.style.display = "none";		        //--- 非表示
		    document.frmKakunin.hidReflectUpdatedFlg.value = 1;					//--- 反映更新ﾌﾗｸﾞｾｯﾄ
	    }
    }

    
    // 入力リセット押下
    function asResetFunction()
    {
	    //反映更新ボタンが押下されていた場合のみ実施
        if ((frmKakunin.hidHanei.value == "1") && (frmKakunin.hidReflectUpdatedFlg.value == "1")
             && (frmKakunin.hidPhase.value != "2") && (frmKakunin.hidPhase.value != "3")
             && (frmKakunin.hidPhase.value != "4")) {
            document.frmKakunin.btnHanei.style.display = "block";        
        }else{
            document.frmKakunin.btnHanei.style.display = "none";
        }
    }

	//-->
    </script>
<%
end sub
%>

<%
function afChkData()
'************************************************************************
'*  関数名　　: afChkData() 
'*  版数　　　: 001
'*  機能概要　: データ存在確認
'*  引数　　　: 無し
'*  戻り値　　: true:有り False:無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'************************************************************************
	afChkData = false	'戻り値セット

	'組織上位データ取得
	xStr= "select 組織上位CD,組織上位名称 from M_組織上位 where 企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 組織上位CD"
	agblnResultFlg = cfMkArraySearchData(xStr,aglngJouiCnt,agstrJouiData,true)
	
	select case agblnResultFlg
	case SQL_SUCCESS
		'組織下位データ取得
		xStr = "SELECT 組織下位CD,組織下位名称,組織上位CD from M_組織下位 where 企業CD = " & aglngKigyoCd 
		xStr = xStr & " ORDER BY 組織上位CD,組織下位CD"
		agblnResultFlg = cfMkArraySearchData(xStr,aglngKaiCnt,agstrKaiData,true)
		select case agblnResultFlg
		case SQL_DATA_NONE
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(3)
			exit function
		case SQL_NG
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_DATA_NONE
		'ﾒｯｾｰｼﾞ表示
		'call asDisplayMsg(9)
		'exit function
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select	

	
	'業態データ取得
	xStr = "select 業態CD,業態名称 from M_業態 where 企業CD = " & aglngKigyoCd
	agblnResultFlg = cfMkArraySearchData(xStr,aglngGyotaiCnt,agstrGyotaiData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE
		'データが無い時の処理
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(1)
		exit function 
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select
	
	'地区データ取得
	xStr = "select 地区CD,地区名称 from M_地区 where 企業CD = " & aglngKigyoCd 
	agblnResultFlg = cfMkArraySearchData(xStr,aglngTikuCnt,agstrTikuData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE
		'データが無い時の処理
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(2)
		exit function 
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select

	'FCｵｰﾅｰｰ(ｼﾞｰ)企業データ取得
	xStr = "select 企業CD,企業名称 from M_企業 where 企業CD <> " & aglngKigyoCd 
	agblnResultFlg = cfMkArraySearchData(xStr,aglngOwnerCnt,agstrOwnerKigyo,true)
	select case agblnResultFlg
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select

	'FCｻﾞｰ企業データ取得
	xStr = "select 企業CD,企業名称 from M_企業 where 企業CD <> " & aglngKigyoCd 
	agblnResultFlg = cfMkArraySearchData(xStr,aglngZerKigyoCnt,agstrZerKigyo,true)
	select case agblnResultFlg
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select

	'ローカルデータ取得
	xStr = "select 配置ﾌｧｲﾙCD,配置ﾌｧｲﾙ概要 from M_配置ﾌｧｲﾙ order by 配置ﾌｧｲﾙCD"
	agblnResultFlg = cfMkArraySearchData(xStr,aplngLocalCnt,apstrLocalData,true)
	select case agblnResultFlg
	case SQL_NG
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end select	
	afChkData = true	'戻り値セット

end function
%>

<%
function afChkKintaiJissekiData()
'************************************************************************
'*  関数名　　: afChkKintaiJissekiData() 
'*  版数　　　: 001
'*  機能概要　: 過去3か月で勤怠実績データが存在している企業かチェック
'*  引数　　　: 無し
'*  戻り値　　: true:有り False:無し
'*  備考　　　:
'*  更新履歴　: 2024/11/07 新規作成 V2A9-870 勤怠締プログラム強化  by メーダーヴィ
'************************************************************************
Dim xSql
Dim xTemp
Dim xJissekiKakuninDate

    afChkKintaiJissekiData = false	'戻り値セット

    'システム日付の3か月前の日付（YYYY/MM/DD）フォーマット
    xJissekiKakuninDate = Format(DateAdd("m",-3,now()),"yyyy/mm/dd") 

    '過去3か月で勤怠実績データ取得
	xSql= ""
    xSql= "SELECT TOP 1 * FROM B_勤怠実績F with(nolock) WHERE 企業CD = " & aglngKigyoCd & " and 年月日 >= '" & xJissekiKakuninDate & "'"
	select case cfGetSearchData(xSql,xTemp,true)
    Case SQL_SUCCESS
            apblnKintaiJissekiFlg = true
            afChkKintaiJissekiData = true
	Case SQL_DATA_NONE
            apblnKintaiJissekiFlg = false
            afChkKintaiJissekiData =true
	Case Else
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afChkKintaiJissekiData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf060")
		Exit function
	End Select

end function
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'*            : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'*            : Rev 16.04.04 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************
Dim xTemp

on error resume next

    'アクセスログの出力
    Call csWriteAccessLog("店舗マスタ")

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	xStr = "select M_店舗.企業CD,M_店舗.店舗CD,M_店舗詳細.自社管理店舗CD,M_店舗.店舗名称,M_店舗.店舗ｶﾅ名称,M_店舗.組織上位CD,M_店舗.組織下位CD,M_店舗.業態CD,M_店舗.地区CD,M_店舗.店長名," 
	xStr = xStr & "M_店舗.所在地郵便番号,M_店舗.所在地1,M_店舗.所在地2,M_店舗.電話番号,M_店舗.FAX番号,M_店舗.ﾒｰﾙｱﾄﾞﾚｽ,M_店舗.坪数,M_店舗.席数,M_店舗.賃貸料,M_店舗.店舗区分," 
	xStr = xStr & "M_店舗.FC区分,M_店舗.ﾒﾆｭｰ発注区分,M_店舗.自動発注区分,M_店舗.FCｵｰﾅｰ企業CD,M_店舗.FCｻﾞｰ企業CD,M_店舗.真FC区分," 
	xStr = xStr & "M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,M_企業店舗別配置ﾌｧｲﾙ情報.配置ﾌｧｲﾙCD, " 
    xStr = xStr & "M_店舗_申請.店舗名称 AS 店舗名称申,M_店舗_申請.店舗ｶﾅ名称 AS 店舗カナ名称申, M_店舗_申請.店舗CD AS 店舗CD申, "    	       
    xStr = xStr & "M_緊急連絡先_企業.FAX as 緊急_FAX,M_緊急連絡先_企業.担当者 as 緊急_担当者, "
    xStr = xStr & "M_緊急連絡先_企業.電話番号 as 緊急_電話番号,M_緊急連絡先_企業.ﾒｰﾙｱﾄﾞﾚｽ as 緊急_ﾒｰﾙｱﾄﾞﾚｽ "
'	xStr = xStr & "更新日付,ﾕｰｻﾞID " 
	xStr = xStr & "from M_店舗 " 
	xStr = xStr & "left join M_店舗詳細 ON M_店舗.企業CD=M_店舗詳細.企業CD and M_店舗.店舗CD=M_店舗詳細.店舗CD " 
	xStr = xStr & "left join M_企業店舗別配置ﾌｧｲﾙ情報 ON M_店舗.企業CD=M_企業店舗別配置ﾌｧｲﾙ情報.企業CD and M_店舗.店舗CD=M_企業店舗別配置ﾌｧｲﾙ情報.店舗CD  " 
    xStr = xStr & "left join M_店舗_申請 ON M_店舗.企業CD = M_店舗_申請.企業CD and M_店舗.店舗CD = M_店舗_申請.店舗CD and M_店舗_申請.反映済ﾌﾗｸﾞ = 0"
    xStr = xStr & "left join M_緊急連絡先_企業 ON M_店舗.企業CD = M_緊急連絡先_企業.企業CD and M_店舗.店舗CD = M_緊急連絡先_企業.店舗CD "
	xStr = xStr & "where M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngTenpoCd
	objRS.Open xStr,objConn
	
'	Response.Write xStr
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	end if

	if objRS.EOF then
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(8)
		exit sub
	else
		agstrTenpoNmSin = objRS("店舗名称申")		'店舗名称（申）
		agstrTenpoNm = objRS("店舗名称")			'店舗名称
		agstrTenpoKanaSin = objRS("店舗カナ名称申")	'店舗カナ名称（申）
		agstrTenpoKana = objRS("店舗カナ名称")	    '店舗カナ名称
        agstrTenpoCdSin = objRS("店舗CD申")         '店舗CD（申）
        aglngJisyaCd = objRS("自社管理店舗Cd")		'自社管理店舗CD

		aglngJouiCd = objRS("組織上位CD")		    '組織上位CD
		aglngKaiCd = objRS("組織下位CD")			'組織下位CD
		aglngGyotaiCd = objRS("業態CD")			'業態CD
		aglngTikuCd = objRS("地区CD")			'地区CD
		agstrTenchoNm = objRS("店長名")			'店長名
		agstrPostNo = objRS("所在地郵便番号")	'所在地郵便番号
		agstrAddress1Nm = objRS("所在地１")		'所在地１
		agstrAddress2Nm = objRS("所在地２")		'所在地２
		agstrTelNo = objRS("電話番号")			'電話番号
		agstrFaxNo = objRS("FAX番号")			'FAX番号
		agstrMail = objRS("ﾒｰﾙｱﾄﾞﾚｽ")			'ﾒｰﾙｱﾄﾞﾚｽ
		aglngTubo = objRS("坪数")				'坪数
		aglngSeki = objRS("席数")				'席数
		agcurTintai = objRS("賃貸料")			'賃貸料
		agintTenpoKbn = objRS("店舗区分")		'店舗区分
		agintTenpoTankaTekiyoKbn = objRS("FC区分")		'店舗単価適用区分		
		agintHattyuKbn = objRS("ﾒﾆｭｰ発注区分")	'ﾒﾆｭｰ発注区分

		agintJidoHatyu = objRS("自動発注区分")	'自動発注区分
		aglngOwnerCd = objRS("FCｵｰﾅｰ企業CD")		'FCｵｰﾅｰ企業CD
		aglngZerKigyoCd = objRS("FCｻﾞｰ企業CD")		'FCｻﾞｰ企業CD
		agintTrueFcKbn = objRS("真FC区分")		'FC区分
		aglngLocalCd = objRS("配置ﾌｧｲﾙCD")		'配置ﾌｧｲﾙCD
		
		agstrOpenDate = objRS("ASPITﾃﾞｰﾀ開始日付")					'開店日
		if agstrOpenDate = "" or isnull(agstrOpenDate) or agstrOpenDate = "0000/00/00"then
			agstrOpenYear = ""							'開店日(年)
			agstrOpenMonth = 0							'開店日(月)
			agstrOpenDay = 0							'開店日(日)
		else
			agstrOpenYear = left(agstrOpenDate,4)		'開店日(年)
			agstrOpenMonth = mid(agstrOpenDate,6,2)		'開店日(月)
			agstrOpenDay = mid(agstrOpenDate,9,2)		'開店日(日)
		end if



		agstrCloseDate = objRS("ASPITﾃﾞｰﾀ終了日付")			'閉店日
		if agstrCloseDate = "" or isnull(agstrCloseDate) or agstrCloseDate = "9999/99/99"then
			agstrCloseYear = ""							'閉店日(年)
			agstrCloseMonth = 0							'閉店日(月)
			agstrCloseDay = 0							'閉店日(日)
		else
			agstrCloseYear = left(agstrCloseDate,4)		'閉店日(年)
			agstrCloseMonth = mid(agstrCloseDate,6,2)	'閉店日(月)
			agstrCloseDay = mid(agstrCloseDate,9,2)		'閉店日(日)
		end if

'		agstrASPITDate = objRS("ASPIT利用開始日")		'ASPIT利用開始日
		if agstrASPITDate = "" or isnull(agstrASPITDate) or agstrASPITDate = "0000/00/00"then
			agstrASPITYear = ""							'ASPIT利用開始日(年)
			agstrASPITMonth = 0							'ASPIT利用開始日(月)
			agstrASPITDay = 0							'ASPIT利用開始日(日)
		else
			agstrASPITYear = left(agstrASPITDate,4)		'ASPIT利用開始日(年)
			agstrASPITMonth = mid(agstrASPITDate,6,2)	'ASPIT利用開始日(月)
			agstrASPITDay = mid(agstrASPITDate,9,2)		'ASPIT利用開始日(日)
		end if

		agstrEmFaxNo = objRS("緊急_FAX")
		agstrEmTantou = objRS("緊急_担当者")
		agstrEmTelNo = objRS("緊急_電話番号")
		agstrEmMail = objRS("緊急_ﾒｰﾙｱﾄﾞﾚｽ")
	end if
	
	call cfCloseDatabase
	
	if aglngJouiCd<>"0" then
		'組織上位データ存在チェック
		xStr ="select 企業CD from M_組織上位 where 企業CD = " & aglngKigyoCd & " AND 組織上位CD = " & aglngJouiCd
		if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
			call asDisplayMsg(9)
			exit sub
		end if
		'組織下位データ存在チェック
		xStr ="select 企業CD from M_組織下位 where 企業CD = " & aglngKigyoCd & " AND 組織上位CD = " & aglngJouiCd & " AND 組織下位CD = " & aglngKaiCd
		if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
			call asDisplayMsg(10)
			exit sub
		end if
	end if
	'業態データ存在チェック
	xStr ="select 企業CD from M_業態 where 企業CD = " & aglngKigyoCd & " AND 業態CD = " & aglngGyotaiCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(11)
		exit sub
	end if
	'地区データ存在チェック
	xStr ="select 地区CD from M_地区 where 企業CD = " & aglngKigyoCd & " AND 地区CD = " & aglngTikuCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(12)
		exit sub
	end if
	if aglngOwnerCd<>"0" then
		'FC企業データ存在チェック
		xStr ="select 企業CD from M_企業 where 企業CD = " & aglngOwnerCd 
		if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
			call asDisplayMsg(13)
			exit sub
		end if
	end if
	
    'データ取得成功時アクセスログの出力
    Call csWriteAccessLogSuccess("店舗マスタ")

	call asMeisaiHTML

end sub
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
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
on error resume next

	if aglngJouiCnt<>0 then
		cgstrSecondValueNm	= "valSoshikikai"			'組織下位リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtSohikikai"				'組織下位リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntSoshikikai"			'組織下位リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrJouiData,cgintFirst)		'配列セット(組織上位)
		call csMoveArray(agstrKaiData,cgintSecond)		'配列セット(組織下位)
		call csMakeSecondArray(agblnResultFlg,aglngJouiCnt,0,2,0,1)	'Java配列セット
	end if
	
	call asHTML_Headder

	if aglngJouiCnt<>0 then
%>
	<body OnLoad="frmKakunin.hidJisyaCd.focus();csChgSecondListValue(frmKakunin.selSosikisitaList,frmKakunin.selSosikiUeList.selectedIndex,'<%=aglngKaiCd%>',true,true,valSoshikikai,txtSohikikai,cntSoshikikai);afPhaseFcKbn();">
<%
	else
%>
	<body OnLoad="frmKakunin.hidJisyaCd.focus();afPhaseFcKbn();"><%
	end if%>	
		<center>
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="440px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngTenpoCd %></label>
					<input type="hidden" name="hidTenCd" value="<% = aglngTenpoCd %>"></td></tr>
				<% call asFieldHTML %>
			</table>

            <table border="0" width="450px" align="center">
            <!-- <table width="495px" align="center"> -->
              <tr><td nowrap colspan = 2>
                <% If agstrJidoToroku = "on" Then %>
                    <input type="checkbox" name="hidjidotoroku" value="on" checked="checked"><font color="red">ASPITからのお知らせを自動登録</font>
                <% Else %>
                    <input type="checkbox" name="hidjidotoroku" value="on"><font color="red">ASPITからのお知らせを自動登録</font>
                <% End If %>
              </td></tr>
            </table>
            <p>

			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr>
				<td>
					<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
					 if (afChkKakunin()){afGetName();frmKakunin.submit();}" id="button1" name="button1"></td>

<% 
    'if agintReflectUpdatedFlg = "0" And agintShinseiChk = "1" And (StrComp(agstrTenpoNmSin,agstrTenpoNm) <> 0) then  
    if agintReflectUpdatedFlg = "0" And agstrTenpoNmSin <> "" then
        agstrhaneibtnvis = "block"
    else
        agstrhaneibtnvis = "none"    
    end if 
%>
				<td>
			       <input type="button" value="反映更新" name="btnHanei" id="btnHanei" style="HEIGHT: 25px; WIDTH: 110px; display :<% = agstrhaneibtnvis %>"
			          onclick="asHaneiFunction();
				      frmKakunin.hidHanei.value='1';">

                </td>

				<td><%
	if aglngJouiCnt<>0 then%>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="reset();csChgSecondListValue(frmKakunin.selSosikisitaList,frmKakunin.selSosikiUeList.selectedIndex,'<%=aglngKaiCd%>',true,true,valSoshikikai,txtSohikikai,cntSoshikikai);
					          afPhaseFcKbn();asResetFunction();
					          if(frmKakunin.selTenkubun.value==1){frmKakunin.selTenpoTankaTekiyoKbn.selectedIndex=0;frmKakunin.selTenpoTankaTekiyoKbn.disabled=true;}else{frmKakunin.selTenpoTankaTekiyoKbn.disabled=false;};
					          <%if agintReflectUpdatedFlg = "0" And agstrTenpoNmSin <> "" then%>
					                afBtnDisplay(1); 
					         <%end if%>
					 "></td><%
	else%>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="reset();afPhaseFcKbn();asResetFunction();
					 if(frmKakunin.selTenkubun.value==1){frmKakunin.selTenpoTankaTekiyoKbn.selectedIndex=0;frmKakunin.selTenpoTankaTekiyoKbn.disabled=true;}else{frmKakunin.selTenpoTankaTekiyoKbn.disabled=false;};
					         <%if agintReflectUpdatedFlg = "0" And agstrTenpoNmSin <> "" then%>
					             afBtnDisplay(1);
					         <%end if%> 
					 "></td><%
	end if%>				
				<td>
					<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afChkAllKoumokuSql();afGetName();frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
				<td align="center">
					<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afChkAllKoumokuSql();frmKakunin.hidPhase.value=4;frmKakunin.action='meisai.asp';frmKakunin.hidjidotoroku.value='';frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
			</table>
        <!-- <input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>"> -->
		</form></center>
	</body>
	</html>
		<%
End sub
%>


<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 東嶋
'*            : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'************************************************************************
'HTML作成
%>
<%
	if aglngJouiCnt<>0 then

		cgstrSecondValueNm	= "valSoshikikai"			'組織下位リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtSohikikai"				'組織下位リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntSoshikikai"			'組織下位リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(agstrJouiData,cgintFirst)		'配列セット(組織上位)
		call csMoveArray(agstrKaiData,cgintSecond)		'配列セット(組織下位)
		call csMakeSecondArray(agblnResultFlg,aglngJouiCnt,0,2,0,1)	'Java配列セット
	end if

	call asHTML_Headder

	if aglngJouiCnt<>0 then
%>
	<body OnLoad="frmKakunin.hidTenCd.focus();csChgSecondListValue(frmKakunin.selSosikisitaList,frmKakunin.selSosikiUeList.selectedIndex,'<%=aglngKaiCd%>',true,true,valSoshikikai,txtSohikikai,cntSoshikikai);afPhaseFcKbn();afChgFcKbn();">
<%
	else
%>
	<body OnLoad="frmKakunin.hidTenCd.focus();afPhaseFcKbn();afChgFcKbn();"><%
	end if%>	
		<center>
		<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase">
			<table WIDTH="440px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input name="hidTenCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4" value="<%=aglngTenpoCd%>">
					<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<% call asFieldHTML %>
			</table>

            <table border="0" width="40%" align="center">
              <tr><td>
                <% If agstrJidoToroku = "on" Then %>
                    <input type="checkbox" name="hidjidotoroku" value="on" checked="checked"><font color="red">ASPITからのお知らせを自動登録</font>
                <% Else %>
                    <input type="checkbox" name="hidjidotoroku" value="on"><font color="red">ASPITからのお知らせを自動登録</font>
                <% End If %>
              </td></tr>
            </table>
     
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr align="center">
				<td>
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8
							 if (afChkShinki()){afGetName();frmKakunin.submit();}" id="button1" name="button1"></td>
				<td><%	
	if aglngJouiCnt<>0 then%>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="reset();csChgSecondListValue(frmKakunin.selSosikisitaList,frmKakunin.selSosikiUeList.selectedIndex,'<%=aglngKaiCd%>',true,true,valSoshikikai,txtSohikikai,cntSoshikikai);
					          afPhaseFcKbn();
					          if(frmKakunin.selTenkubun.value==1){frmKakunin.selTenpoTankaTekiyoKbn.selectedIndex=0;frmKakunin.selTenpoTankaTekiyoKbn.disabled=true;}else{frmKakunin.selTenpoTankaTekiyoKbn.disabled=false;};"></td><%
	else%>
					<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" 
					 onclick="reset();afPhaseFcKbn();
					 if(frmKakunin.selTenkubun.value==1){frmKakunin.selTenpoTankaTekiyoKbn.selectedIndex=0;frmKakunin.selTenpoTankaTekiyoKbn.disabled=true;}else{frmKakunin.selTenpoTankaTekiyoKbn.disabled=false;};"><%
	end if%></tr>
			</table>
		</form></center>
	</table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asFieldHTML()
'************************************************************************
'*  関数名　　: asFieldHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細部HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'*            : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'*            : Rev 14.04.01 「店舗区分：配送部門」選択時、「FC区分：直営」固定で非活性にする by 佐藤
'************************************************************************
dim xDisable
dim xDisable2
dim xDisable3

Dim TenpoNmSinClor
Dim TenpoKanaSinClor
	'自社管理店舗ｺｰﾄﾞの文字変換
	if aglngJisyaCd = "0" then aglngJisyaCd = "" 
	
'申請項目文字色判定
    '店舗名称(申)
    if (StrComp(agstrTenpoNmSin,agstrTenpoNm) <> 0) then
		TenpoNmSinClor = "#ff0000"
	else
		TenpoNmSinClor = "#000000"
	end if
	
    '店舗ｶﾅ名称(申)
    if (StrComp(agstrTenpoKanaSin,agstrTenpoKana) <> 0) then
		TenpoKanaSinClor = "#ff0000"
	else
		TenpoKanaSinClor = "#000000"
	end if

%>

	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自社管理店舗ｺｰﾄﾞ</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidJisyaCd" style="HEIGHT: 22px; WIDTH: 100px; text-align:right" value="<%=aglngJisyaCd%>" maxlength="10" type="search"></td></tr> 

    <%  '申請反映済ﾌﾗｸﾞが0 つまり、申請有りであれば表示
        if (agintReflectUpdatedFlg = "0" Or agintReflectUpdatedFlg = "2") And agstrTenpoNmSin <> "" And (StrComp(agstrTenpoNmSin,agstrTenpoNm) <> 0) And agintPhase <> 4 then %>
        <tr>
		    <td nowrap bgcolor="FFCD35" height="26px"><font color="red">店舗名称(申)</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" value=""><font color="<% = "#ff0000" %>"><%= agstrTenpoNmSin%>
                <input type="hidden" name="hidTenpoNmSin" value="<% = agstrTenpoNmSin %>">
		    </td></tr>
    <%  elseif (agintReflectUpdatedFlg = "0" Or agintReflectUpdatedFlg = "2") And agstrTenpoNmSin <> "" And (StrComp(agstrTenpoNmSin,agstrTenpoNm) = 0) And agintPhase <> 4 then %>
        <tr>
		    <td nowrap bgcolor="FFCD35" height="26px"><font color="red">店舗名称(申)</font></td>
		    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" value=""><font color="<% = "black" %>"><%= agstrTenpoNmSin%>
                <input type="hidden" name="hidTenpoNmSin" value="<% = agstrTenpoNmSin %>">
		    </td></tr>
    <% end if %>
    
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidTenpoNm" style="HEIGHT: 22px; WIDTH: 160px" value="<%=agstrTenpoNm%>" maxlength="30" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>

    <% if (agintReflectUpdatedFlg = "0" Or agintReflectUpdatedFlg = "2") And agstrTenpoKanaSin <> "" And (StrComp(agstrTenpoKanaSin,agstrTenpoKana) <> 0) And agintPhase <> 4 then%>
	<tr>
		<td nowrap bgcolor="FFCD35" height="26px"><font color="red">店舗ｶﾅ名称(申)</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" value=""><font color="<% = "#ff0000" %>"><%=agstrTenpoKanaSin%>
			<input type="hidden" name="hidTenpoKanaSin" value="<% = agstrTenpoKanaSin %>">
		</td></tr>
    <% elseif (agintReflectUpdatedFlg = "0" Or agintReflectUpdatedFlg = "2") And agstrTenpoKanaSin <> "" And (StrComp(agstrTenpoKanaSin,agstrTenpoKana) = 0) And agintPhase <> 4 then %>
		<td nowrap bgcolor="FFCD35" height="26px"><font color="red">店舗ｶﾅ名称(申)</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" value=""><font color="<% = "black" %>"><%=agstrTenpoKanaSin%>
			<input type="hidden" name="hidTenpoKanaSin" value="<% = agstrTenpoKanaSin %>">
		</td></tr>
    <% end if %>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗ｶﾅ名称</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidTenpoKana" style="HEIGHT: 22px; WIDTH: 160px" value="<%=agstrTenpoKana%>" maxlength="30" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織上位名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selSosikiUeList" style="WIDTH:270px" ONCHANGE="frmKakunin.hidPhase.value=0;csChgSecondListValue(frmKakunin.selSosikisitaList,this.selectedIndex,null,true,true,valSoshikikai,txtSohikikai,cntSoshikikai);">
			<%
				call csMakeList(agstrJouiData,0,1,aglngJouiCd,true,aglngJouiCnt)
			%>
			</select>
			<input type="hidden" name="hidJouiNm"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">組織下位名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selSosikisitaList" style="WIDTH:270px">
			<%
			if aglngJouiCnt=0 then%>
				<option value="NOSELECT">選択なし</option><%
			end if%>
			</select>
			<input type="hidden" name="hidKaiNm"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selGyouList" style="WIDTH:270px">
			<%
				call csMakeList(agstrGyotaiData,0,1,aglngGyotaiCd,false,aglngGyotaiCnt)
 			%>
			</select>
			<input type="hidden" name="hidGyotaiNm"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">地区名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selTikuList" style="WIDTH:270px">
			<%
				call csMakeList(agstrTikuData,0,1,aglngTikuCd,false,aglngTikuCnt)
			%>
			</select>
			<input type="hidden" name="hidTikuNm"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店長名</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidTentyou" style="HEIGHT: 22px; WIDTH: 130px" value="<%=agstrTenchoNm%>" maxlength="20" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地郵便番号</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidYubin" style="HEIGHT: 22px; WIDTH: 80px" value="<%=agstrPostNo%>" maxlength="8">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-9999</td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地1</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidSyozai1" style="HEIGHT: 22px; WIDTH: 270px" value="<%=agstrAddress1Nm%>" maxlength="50" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">所在地2</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidSyozai2" style="HEIGHT: 22px; WIDTH: 270px" value="<%=agstrAddress2Nm%>" maxlength="50" type="search"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">電話番号</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidDenNo" style="HEIGHT: 22px; WIDTH: 120px" value="<%=agstrTelNo%>" maxlength="13" type="search">
			<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17">(例) 999-999-9999</td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FAX番号</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidFaxNo" style="HEIGHT: 22px; WIDTH: 120px" value="<%=agstrFaxNo%>" maxlength="13" type="search">(例) 999-999-9999</td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidMail" style="HEIGHT: 22px; WIDTH: 270px" value="<%=agstrMail%>" maxlength="50" type="search"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">坪数</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidTubo" style="HEIGHT: 22px; WIDTH: 50px; text-align:right" value="<%=aglngTubo%>" maxlength="5"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">席数</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidSekisu" style="HEIGHT: 22px; WIDTH: 50px; text-align:right" value="<%=aglngSeki%>" maxlength="5"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">賃貸料</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidYatin" style="HEIGHT: 22px; WIDTH: 80px; text-align:right" value="<%=agcurTintai%>" maxlength="8"></td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗区分</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selTenkubun" style="WIDTH:80px"
			onchange="if(this.value==1){
			        selTenpoTankaTekiyoKbn.selectedIndex=0;
			        selTenpoTankaTekiyoKbn.disabled=true;
			        selTrueFccd.disabled=false;	
			    }else{
			        selTenpoTankaTekiyoKbn.disabled=false;
			        selTrueFccd.disabled=false;	
			        if (this.value==2) {
			            selTrueFccd.selectedIndex=0;
			            selTrueFccd.disabled=true;			        
			        }
			    };">
			<%	select case clng(agintTenpoKbn) %>
			<%	case 1
				xDisable2 = "disabled"
				xDisable3 = ""
			%>
				<option value="0">店舗</option>
				<option value="1" selected>本部</option>
				<option value="2">配送部門</option>
			<%	case 2
				xDisable2 = ""
				xDisable3 = "disabled"
				agintTrueFcKbn = 0
			%>
				<option value="0">店舗</option>
				<option value="1">本部</option>
				<option value="2" selected>配送部門</option>
				
			<%	case else
				xDisable2 = ""
				xDisable3 = ""
			%>
				<option value="0" selected>店舗</option>
				<option value="1">本部</option>
				<option value="2">配送部門</option>
			<%	end select%>
			</select>
			<input type="hidden" name="hidTenKbnNm">
	    </td>
    </tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FC区分</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selTrueFccd" style="WIDTH:60px" 
			 onchange="afPhaseFcKbn();afChgFcKbn();" <%=xDisable3%>>
			 
			 
			<% if clng(agintTrueFcKbn) <> 1 then 
				xDisable = "disabled"%>
				<option value="0" selected>直営</option>
				<option value="1">ＦＣ</option>
			<% else 
			
				xDisable = ""%>
				<option value="0">直営</option>
				<option value="1" selected>ＦＣ</option>
			<% end if %>
			</select>
			<input type="hidden" name="hidFcKbnNm">
                    
            <% if (apblnKintaiJissekiFlg) then %>
            <div>    
                <span style="color:red"><br>※FC情報を変更する場合は、変更前後の勤怠締年月度が
                <br> 一致している場合のみ更新可能です。</span>
            </div>
            <% end if %>
	    </td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗単価適用区分</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--	<select size="1" id="HyoujiKensuList" name="selTenpoTankaTekiyoKbn" style="WIDTH:60px" 
			 onchange="if (this.value==0){selOwner.selectedIndex=0;selOwner.disabled=true;}else{selOwner.disabled=false;};">-->
			<select size="1" name="selTenpoTankaTekiyoKbn" style="WIDTH:60px"<%=xDisable2%>>
			<% if clng(agintTenpoTankaTekiyoKbn) <> 1 then 
				xDisable = "disabled"%>
				<option value="0" selected>しない</option>
				<option value="1">する</option>
			<% else 
				xDisable = ""%>
				<option value="0">しない</option>
				<option value="1" selected>する</option>
			<% end if %>
			</select>
			<input type="hidden" name="hidTenpoTankaTekiyoKbnNm"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FCｵｰﾅｰ(ｼﾞｰ)企業</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selOwner" style="WIDTH:270px" <%=xDisable%>>
			<%
				call csMakeList(agstrOwnerKigyo,0,1,aglngOwnerCd,true,aglngOwnerCnt)
			%>
			</select>
			<input type="hidden" name="hidOwnerNm"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">FCｻﾞｰ企業</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selZerKigyo" style="WIDTH:270px" <%=xDisable%>>
			<%
				call csMakeList(agstrZerKigyo,0,1,aglngZerKigyoCd,true,aglngZerKigyoCnt)
			%>
			</select>
			<input type="hidden" name="hidZerKigyoNm"></td></tr>
		<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ発注区分</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiKensuList" name="selMenuKbn" style="WIDTH:60px">
			<% if clng(agintHattyuKbn) <> 1 then %>
				<option value="0" selected>しない</option>
				<option value="1">する</option>
			<% else %>
				<option value="0">しない</option>
				<option value="1" selected>する</option>
			<% end if %>
			</select>
			<input type="hidden" name="hidHattyuKbnNm"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">自動発注区分</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selJidoHatyu" style="WIDTH:60px">
			<% SELECT case clng(agintJidoHatyu) 
				CASE 0  %>
				<option value="0" selected>しない</option>
				<option value="1">予測</option>
				<option value="2">予算</option>
			<%  CASE 1 %>
				<option value="0">しない</option>
				<option value="1" selected>予測</option>
				<option value="2">予算</option>
			<%  CASE 2 %>
				<option value="0">しない</option>
				<option value="1">予測</option>
				<option value="2" selected>予算</option>
			<% end select %>
			</select>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開店日</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtOpenYear" style="HEIGHT: 22px; WIDTH: 40px;  text-align:right" value="<%=agstrOpenYear%>" maxlength="4">
			年
			<select size="1" name="selOpenMonth" style="WIDTH:40px">
				<% call asMakeMonth(agstrOpenMonth)%>
			</select>
			月
			<select size="1" name="selOpenDay" style="WIDTH:40px">
				<% call asMakeDate(agstrOpenDay) %>
			</select>
			日　					
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">閉店日</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="txtCloseYear" style="HEIGHT: 22px; WIDTH: 40px;  text-align:right" value="<%=agstrCloseYear%>" maxlength="4">
			年
			<select size="1" name="selCloseMonth" style="WIDTH:40px">
				<% call asMakeMonth(agstrCloseMonth)%>
			</select>
			月
			<select size="1" name="selCloseDay" style="WIDTH:40px">
				<% call asMakeDate(agstrCloseDay) %>
			</select>
			日　			
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ローカルシステム</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" name="selLocal" style="WIDTH:150px">
				<option value="0">未使用
			<%
				call csMakeList(apstrLocalData,0,1,aglngLocalCd,false,aplngLocalCnt)
			%>
			</select>
			<input type="hidden" name="hidLocalNm"></td></tr>
	<tr height="27px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2" align="center"><font color="white">緊急連絡先</font></td>
    </tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】FAX</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidEmFaxNo" style="HEIGHT: 22px; WIDTH: 130px" value="<%=agstrEmFaxNo%>" maxlength="13" type="search">(例) 999-999-9999</td></tr> 			
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】担当窓口</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidEmTanto" style="HEIGHT: 22px; WIDTH: 200px" value="<%=agstrEmTantou%>" maxlength="100" type="search">(氏名)</td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】電話番号</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidEmTelNo" style="HEIGHT: 22px; WIDTH: 130px" value="<%=agstrEmTelNo%>" maxlength="13" type="search">(例) 999-999-9999</td></tr> 
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">【緊急】ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input name="hidEmMail" style="HEIGHT: 22px; WIDTH: 270px" value="<%=agstrEmMail%>" maxlength="50" type="search">
		</td></tr>

		<input type="hidden" name="hidHanei" value="<%= agintHanei %>">
        <input type="hidden" name="hidTenCdSin" value="<% = agstrTenpoCdSin %>">		
        <input type="hidden" name="hidBackflg" value="<% = agintBackflg %>">
        <input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
        <input type="hidden" name="hidShinseiChk" value="<% = agintShinseiChk %>">
 
<%
end sub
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
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 東嶋
'*            : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'*            : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'*            : Rev 14.04.01 M_店舗仕入先選択の取引終了日を更新   by 佐藤
'*            : Rev 17.3.30 No.17_008 会員様個人情報の名称(企業・店舗・仕入先・営業所・メーカー)自動変更機能（s-54） by チュン
'************************************************************************
dim xTemp
Dim apintRecCont	'更新レコード件数
Dim apstrClose
Dim retAspit            '共通関数戻り値
Dim xstrTenpomeishou
Dim systemDate      'システム日付
Dim datecomp        '終了日付とシステム日付の比較
Dim xBumonCdCnt
Dim xBumonCdTbl()
Dim xIdx
Dim apstrDetail
Dim xSql

on error resume next
	'自社管理店舗ｺｰﾄﾞの文字変換
	if aglngJisyaCd = "" then aglngJisyaCd = "0" 
	
	if agstrCloseDate = "0000/00/00" or agstrCloseDate = "" or isnull(agstrCloseDate) = true then
		apstrClose = "9999/99/99"
	else	
		apstrClose = agstrCloseDate
	end if	

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	xStr ="select 企業CD,店舗CD,店舗名称,店舗ｶﾅ名称,組織上位CD,組織下位CD,業態CD,地区CD,店長名," & _
	       "所在地郵便番号,所在地1,所在地2,電話番号,FAX番号,ﾒｰﾙｱﾄﾞﾚｽ,坪数,席数,賃貸料,店舗区分," & _
	       "FC区分,ﾒﾆｭｰ発注区分,更新日付,ﾕｰｻﾞID from M_店舗" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(8)
		exit sub
	else
		'データチェック
		call asChgData
		
		'データ更新
'		objRS("店舗名称") = agstrTenpoNm
'		objRS("店舗ｶﾅ名称") = agstrTenpoKana
'		objRS("組織上位CD") = aglngJouiCd
'		objRS("組織下位CD") = aglngKaiCd
'		objRS("業態CD") = aglngGyotaiCd
'		objRS("地区CD") = aglngTikuCd
'		objRS("店長名") = agstrTenchoNm
'		objRS("所在地郵便番号") = agstrPostNo
'		objRS("所在地1") = agstrAddress1Nm
'		objRS("所在地2") = agstrAddress2Nm
'		objRS("電話番号") = agstrTelNo
'		objRS("FAX番号") = agstrFaxNo
'		objRS("ﾒｰﾙｱﾄﾞﾚｽ") = agstrMail
'		objRS("坪数") = aglngTubo
'		objRS("席数") = aglngSeki
'		objRS("賃貸料") = agcurTintai
'		objRS("店舗区分") = agintTenpoKbn
'		objRS("FC区分") = agintTrueFcKbn
'		objRS("ﾒﾆｭｰ発注区分") = agintHattyuKbn
'		objRS("更新日付") = cfSetDatetime()
'		objRS("ﾕｰｻﾞID") = agstrUserID
'		objRS.Update 
		xstrTenpomeishou = objRS("店舗名称")
		objConn.BeginTrans
		
		xStr = "UPDATE M_店舗 SET "
		xStr = xStr & "店舗名称 = '" & agstrTenpoNm & "',"
		xStr = xStr & "店舗ｶﾅ名称 = '" & agstrTenpoKana & "',"
		xStr = xStr & "組織上位CD = " & aglngJouiCd & ","
		xStr = xStr & "組織下位CD = " & aglngKaiCd & ","
		xStr = xStr & "業態CD = " & aglngGyotaiCd & ","
		xStr = xStr & "地区CD = " & aglngTikuCd & ","
		xStr = xStr & "店長名 = '" & agstrTenchoNm & "',"
		xStr = xStr & "所在地郵便番号 = '" & agstrPostNo & "',"
		xStr = xStr & "所在地1 = '" & agstrAddress1Nm & "',"
		xStr = xStr & "所在地2 = '" & agstrAddress2Nm & "',"
		xStr = xStr & "電話番号 = '" & agstrTelNo & "',"
		xStr = xStr & "FAX番号 = '" & agstrFaxNo & "',"
		xStr = xStr & "ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrMail & "',"
		xStr = xStr & "坪数 = " & aglngTubo & ","
		xStr = xStr & "席数 = " & aglngSeki & ","
		xStr = xStr & "賃貸料 = " & agcurTintai & ","
		xStr = xStr & "店舗区分 = " & agintTenpoKbn & ","
		xStr = xStr & "FC区分 = " & agintTenpoTankaTekiyoKbn & ","
		xStr = xStr & "ﾒﾆｭｰ発注区分 = " & agintHattyuKbn & ","

'*** Rev.1.1.0 Begin ***
		xStr = xStr & "自動発注区分 = " & agintJidoHatyu & ","
'		xStr = xStr & "開店日 = '" & agstrOpenDate & "',"
'		xStr = xStr & "ASPIT利用開始日 = '" & agstrASPITDate & "',"
'		xStr = xStr & "閉店日 = '" & apstrClose & "',"
'*** Rev.1.1.0 End ***

		xStr = xStr & "FCｵｰﾅｰ企業CD = " & aglngOwnerCd & ","
		xStr = xStr & "FCｻﾞｰ企業CD = " & aglngZerKigyoCd & ","
		xStr = xStr & "真FC区分 = " & agintTrueFcKbn & ","		
		xStr = xStr & "ﾕｰｻﾞID = '" & agstrUserID & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime() & "'"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd

		objConn.EXECUTE xStr,apintRecCont
	
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
	        Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf060")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
	        call cfCloseDatabase
	        exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
'			call asDisplayMsg(6)

			objRS.close
			
			if cstr(aglngLocalCd) = "0" then
				xStr = "DELETE FROM M_企業店舗別配置ﾌｧｲﾙ情報 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			else
				xStr = "SELECT 配置ﾌｧｲﾙCD FROM M_企業店舗別配置ﾌｧｲﾙ情報 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
				objRS.Open xStr,objConn,3,3
	
				if objRS.EOF then
					xStr = "INSERT INTO M_企業店舗別配置ﾌｧｲﾙ情報 VALUES (" 
					xStr = xStr & aglngKigyoCd & "," & aglngTenpoCd & "," & aglngLocalCd & ",'" 
					xStr = xStr & agstrUserID & "','" & FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss") & "')"
				else
					xStr = "UPDATE M_企業店舗別配置ﾌｧｲﾙ情報 SET 配置ﾌｧｲﾙCD = " & aglngLocalCd 
					xStr = xStr & ",ﾕｰｻﾞID = '" & agstrUserID & "'"
					xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' "
					xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
				end if
				objRS.close
			end if
			objconn.execute xStr,apintRecCont
			if err<>0 then
				'ﾒｯｾｰｼﾞ表示
	            Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf060")
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans
	            call cfCloseDatabase
	            exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示
	
				xStr = "SELECT 店舗CD FROM M_店舗詳細 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
				objRS.Open xStr,objConn,3,3
	
				if objRS.EOF then
					xStr = "INSERT INTO M_店舗詳細 VALUES (" 
					xStr = xStr & aglngKigyoCd & "," & aglngTenpoCd & ",'" & agstrOpenDate & "','"  & apstrClose & "',"
					xStr = xStr & aglngJisyaCd & ",'" & agstrUserID & "','" & FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss") & "')"
				else
					xStr = "UPDATE M_店舗詳細 SET "
					xStr = xStr & " ASPITﾃﾞｰﾀ開始日付 = '" & agstrOpenDate & "'"
					xStr = xStr & ",ASPITﾃﾞｰﾀ終了日付 = '" & apstrClose & "'"
					xStr = xStr & ",自社管理店舗CD = " & aglngJisyaCd
					xStr = xStr & ",ﾕｰｻﾞID = '" & agstrUserID & "'"
					xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' "
					xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
				end if
                objRS.close
				objconn.execute xStr,apintRecCont

				if err<>0 then
					'ﾒｯｾｰｼﾞ表示
	                Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf060")
					CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					call asDisplayMsg(99)
					objConn.RollbackTrans
	                call cfCloseDatabase
	                exit sub
				else
					'ﾒｯｾｰｼﾞ表示
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
                '-------------- M_緊急連絡先_企業 の 更新 ---------------------------------
				    xStr = "SELECT * FROM M_緊急連絡先_企業 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
				    objRS.Open xStr,objConn,3,3

				    if objRS.EOF then
 		                xStr = "INSERT INTO M_緊急連絡先_企業 (" 
	                    xStr = xStr & "企業名,企業CD,店舗CD,店舗名称,店舗ｶﾅ名称,"
	                    xStr = xStr & "店長名,郵便番号,所在地1,所在地2,電話番号,担当者,FAX,ﾒｰﾙｱﾄﾞﾚｽ"
	                    xStr = xStr & ") VALUES ("
		                xStr = xStr & "'" &Session("WK_ComName") & "','" & aglngKigyoCd & "','" & aglngTenpoCd & "','" & agstrTenpoNm & "','"  & agstrTenpoKana & "',"
	                    xStr = xStr & "'" & agstrTenchoNm & "',"
	                    xStr = xStr & "'" & agstrPostNo & "',"
	                    xStr = xStr & "'" & agstrAddress1Nm & "',"
	                    xStr = xStr & "'" & agstrAddress2Nm & "',"
	                    xStr = xStr & "'" & agstrEmTelNo & "',"
	                    xStr = xStr & "'" & agstrEmTantou & "',"
	                    xStr = xStr & "'" & agstrEmFaxNo & "',"
	                    xStr = xStr & "'" & agstrEmMail & "')"
				    else
					    xStr = "UPDATE M_緊急連絡先_企業 SET "
					    xStr = xStr & " 店舗名称 = '" & agstrTenpoNm & "'"
					    xStr = xStr & " ,店舗ｶﾅ名称 = '" & agstrTenpoKana & "'"
					    xStr = xStr & " ,店長名 = '" & agstrTenchoNm & "'"
					    xStr = xStr & " ,郵便番号 = '" & agstrPostNo & "'"
					    xStr = xStr & " ,所在地1 = '" & agstrAddress1Nm & "'"
					    xStr = xStr & " ,所在地2 = '" & agstrAddress2Nm & "'"
					    xStr = xStr & " ,電話番号 = '" & agstrEmTelNo & "'"
					    xStr = xStr & ",担当者 = '" & agstrEmTantou & "'"
					    xStr = xStr & ",FAX = '" & agstrEmFaxNo & "'"
					    xStr = xStr & ",ﾒｰﾙｱﾄﾞﾚｽ = '" & agstrEmMail & "' "
					    xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd & " and ID = "
                        xStr = xStr & "(SELECT MIN(ID) FROM M_緊急連絡先_企業 WHERE 企業CD = " & "'" & aglngKigyoCd & "'" & " AND 店舗CD = " & "'" & aglngTenpoCd & "')"
				    end if
				    objconn.execute xStr,apintRecCont
                    objRS.close

				    if err<>0 then
					    'ﾒｯｾｰｼﾞ表示
	                    Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf060")
					    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
					    call asDisplayMsg(99)
					    objConn.RollbackTrans
	                    call cfCloseDatabase
	                    exit sub
				    else
					    'ﾒｯｾｰｼﾞ表示
					    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)

                        '---------- M_店舗_申請 の 更新 ---------------------------------
                        if (agintHanei = "1") then
					        xStr = "UPDATE M_店舗_申請 SET "
					        xStr = xStr & "反映済ﾌﾗｸﾞ = 1"
					        xStr = xStr & ",更新日付 = '" & cfSetdatetime() & "' "
					        xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd & " and 反映済ﾌﾗｸﾞ = 0"
				            objconn.execute xStr,apintRecCont
                        end if                   

			            if err<>0 then
				            'ﾒｯｾｰｼﾞ表示
	                        Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf060")
				            CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				            call asDisplayMsg(99)
				            objConn.RollbackTrans
	                        call cfCloseDatabase
	                        exit sub
                        else
				            'ﾒｯｾｰｼﾞ表示
				            CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				            
				            
				            ' -- add sta 2014.04.01 --
                            '---------- M_店舗仕入先選択 の 更新 ---------------------------------
                            '閉店日が設定されている場合のみ更新対象
                            if (apstrClose <> "9999/99/99") then
                                'M_店舗仕入先選択の取引終了日が、"9999/99/99"もしくは取引終了日＞閉店日の場合のみ更新
					            xStr = "UPDATE M_店舗仕入先選択 SET "
					            xStr = xStr & " 取引終了日 = '" & apstrClose & "'"
					            xStr = xStr & " ,ﾕｰｻﾞID = '" & agstrUserID & "'"
					            xStr = xStr & " ,更新日付 = '" & cfSetdatetime() & "'"
					            xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
					            xStr = xStr & " and ( M_店舗仕入先選択.取引終了日 = '9999/99/99'"
					            xStr = xStr & " or M_店舗仕入先選択.取引終了日 > '" & apstrClose & "'"
					            xStr = xStr & " ) "
				                objconn.execute xStr,apintRecCont
                            end if                   

			                if err<>0 then
				                'ﾒｯｾｰｼﾞ表示
	                            Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf060")
				                CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				                call asDisplayMsg(99)
				                objConn.RollbackTrans
	                            call cfCloseDatabase
	                            exit sub
                            else
				                'ﾒｯｾｰｼﾞ表示
				                CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)

                                '画面.店舗名称が変更された場合、M_ユーザの更新処理を行う
                                '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
                                '☆ M_ユ―ザ更新
                                '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
    
                                '店舗名称修正がある場合
                                if (xstrTenpomeishou <> agstrTenpoNm) then
	                                xStr = "UPDATE  M_ユーザ SET"
	                                xStr = xStr & " 店舗名称  = '" & agstrTenpoNm & "'"
	                                xStr = xStr & ",更新日付 = '" & cfSetDatetime & "'"
	                                xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
                                    xStr = xStr & " AND 店舗CD = " & aglngTenpoCd 
	                                xStr = xStr & " AND 利用者区分 IN (" & CON_HONBU & "," & CON_TENPO & ")"		
	                                objConn.EXECUTE xStr,apintRecCont
                                    '修正失敗
                                    if err<>0 then
	                                    'メッセージ表示
	                                    call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf060")
	                                    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	                                    call asDisplayMsg(99)
	                                    objConn.RollbackTrans
	                                    call cfCloseDatabase
	                                    exit sub
                                    else
	                                    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
                                    end if
                                end if
                           
				            end if 
				            
				            ' -- add end 2014.04.01 --				            
    				            
				            'call asDisplayMsg(6)
				            objConn.CommitTrans
                        end if
				    end if
				end if
                '-----------------------------------------------------------------------------------
			end if
		end if
		
	end if

    'システム日付の２か月前の日付（YYYY/MM/DD）フォーマット

    systemDate = Format(DateAdd("m",-2,now()),"yyyy/mm/dd") 
    datecomp = StrComp(systemDate,apstrClose)

    If datecomp = -1 OR datecomp = 0 Then
        'PM_請求システム連携_請求階層2プロシージャ実行
        If Not(afProcedureSeikyuKaiso2()) Then
            call asDisplayMsg(99)
            Exit sub
        End If
    
        xSql = "SELECT 部門CD FROM M_部門 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
        Select Case cfMkArraySearchData(xSql, xBumonCdCnt, xBumonCdTbl, false)
        Case SQL_NG
            'エラー
            Call csOutputLogTxt(err.number, "asKoushinHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf060")
            Exit sub
        End Select
        On Error Resume Next

        If xBumonCdCnt > 0 Then
            For xIdx = 0 To (xBumonCdCnt - 1)             
                'PM_請求システム連携_請求階層3プロシージャ実行
                xSql = ""
                xSql = "EXEC [dbo].[PM_請求システム連携_請求階層3]"
                xSql = xSql & " @numUserKbn=3"
                xSql = xSql & ",@numKaisou1Cd=" &aglngKigyoCd 
                xSql = xSql & ",@numKaisou2Cd=" &aglngTenpoCd 
                xSql = xSql & ",@numKaisou3Cd=" &xBumonCdTbl(0,xIdx)

                objConn.execute xSql

                If err <> 0 Then
                    'エラー 
                    apstrDetail = "afProcedureSeikyuKaiso3(meisai.asp):" & err.Description & "【SQL】" & xSql
                    Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
                    Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求階層3]の再実行が必要です。【SQL】："& xSql)
                    apintErrCd = 99
                    Exit sub
                End If             
            Next
        End If       
    End if
  
    '------------ ASPITからのお知らせを自動登録するにチェックが入っている場合、登録処理を実行 ------------
    If agstrJidoToroku <> "" then
        retAspit = aspitinfo(4,aglngKigyoCd,Session("WK_ComName"),aglngTenpoCd,agstrTenpoNm,agstrEmFaxNo,agstrEmTantou,agstrEmTelNo,agstrEmMail,1)

        If retAspit = 0 Then

        ElseIf retAspit = 1 Then
            'ﾒｯｾｰｼﾞ表示
            call asDisplayMsg(17)    
            exit sub
        ElseIf retAspit = 2 Then
            'ﾒｯｾｰｼﾞ表示
            call asDisplayMsg(15)    
            exit sub
        End If

    End If

    call asDisplayMsg(6)

	'データベース接続解除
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
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 東嶋
'*            : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'*            : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'************************************************************************
dim xTemp
	Dim apintRecCont	'更新レコード件数
	Dim apstrClose
dim retAspit            '共通関数戻り値

on error resume next
	'自社管理店舗ｺｰﾄﾞの文字変換
	if aglngJisyaCd = "" then aglngJisyaCd = "0"  
	
	if agstrCloseDate = "0000/00/00" or agstrCloseDate = "" or isnull(agstrCloseDate) = true then
		apstrClose = "9999/99/99"
	else	
		apstrClose = agstrCloseDate
	end if

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'データ重複チェック
	xStr ="select 店舗CD from M_店舗" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	objRS.Open xStr,objConn
	
	if objRS.EOF=false then
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(7)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if


	objRS.Close
'	xStr ="select 企業CD,店舗CD,店舗名称,店舗ｶﾅ名称,組織上位CD,組織下位CD,業態CD,地区CD,店長名," & _
'	       "所在地郵便番号,所在地1,所在地2,電話番号,FAX番号,ﾒｰﾙｱﾄﾞﾚｽ,坪数,席数,賃貸料,店舗区分," & _
'	       "FC区分,ﾒﾆｭｰ発注区分,更新日付,ﾕｰｻﾞID from M_店舗" 
'	objRS.Open xStr,objConn,3,3
	
	'データチェック
	call asChgData
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = aglngKigyoCd
'	objRS("店舗CD") = aglngTenpoCd
'	objRS("店舗名称") = agstrTenpoNm
'	objRS("店舗ｶﾅ名称") = agstrTenpoKana
'	objRS("組織上位CD") = aglngJouiCd
'	objRS("組織下位CD") = aglngKaiCd
'	objRS("業態CD") = aglngGyotaiCd
'	objRS("地区CD") = aglngTikuCd
'	objRS("店長名") = agstrTenchoNm
'	objRS("所在地郵便番号") = agstrPostNo
'	objRS("所在地1") = agstrAddress1Nm
'	objRS("所在地2") = agstrAddress2Nm
'	objRS("電話番号") = agstrTelNo
'	objRS("FAX番号") = agstrFaxNo
'	objRS("ﾒｰﾙｱﾄﾞﾚｽ") = agstrMail
'	objRS("坪数") = aglngTubo
'	objRS("席数") = aglngSeki
'	objRS("賃貸料") = agcurTintai
'	objRS("店舗区分") = agintTenpoKbn
'	objRS("FC区分") = agintTrueFcKbn
'	objRS("ﾒﾆｭｰ発注区分") = agintHattyuKbn
'	objRS("更新日付") = cfSetDatetime()
'	objRS("ﾕｰｻﾞID") = agstrUserID
'	objRS.Update
	
	objConn.BeginTrans
	
	xStr = "INSERT INTO M_店舗 ("
	xStr = xStr & "企業CD,店舗CD,店舗名称,店舗ｶﾅ名称,組織上位CD,組織下位CD,"
	xStr = xStr & "業態CD,地区CD,店長名,所在地郵便番号,所在地1,所在地2,電話番号,"
	xStr = xStr & "FAX番号,ﾒｰﾙｱﾄﾞﾚｽ,坪数,席数,賃貸料,店舗区分,FC区分,ﾒﾆｭｰ発注区分,"
'*** Rev.1.1.0 Begin ***
	xStr = xStr & "自動発注区分," 
'	xStr = xStr & "開店日,ASPIT利用開始日,閉店日,"
'*** Rev.1.1.0 End ***
	xStr = xStr & "FCｵｰﾅｰ企業CD,FCｻﾞｰ企業CD,真FC区分," 
	xStr = xStr & "ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & "," 
	xStr = xStr & aglngTenpoCd & ","
	xStr = xStr & "'" & agstrTenpoNm & "',"
	xStr = xStr & "'" & agstrTenpoKana & "',"
	xStr = xStr & aglngJouiCd & ","
	xStr = xStr & aglngKaiCd & ","
	xStr = xStr & aglngGyotaiCd & ","
	xStr = xStr & aglngTikuCd & ","
	xStr = xStr & "'" & agstrTenchoNm & "',"
	xStr = xStr & "'" & agstrPostNo & "',"
	xStr = xStr & "'" & agstrAddress1Nm & "',"
	xStr = xStr & "'" & agstrAddress2Nm & "',"
	xStr = xStr & "'" & agstrTelNo & "',"
	xStr = xStr & "'" & agstrFaxNo & "',"
	xStr = xStr & "'" & agstrMail & "',"
	xStr = xStr & aglngTubo & ","
	xStr = xStr & aglngSeki & ","
	xStr = xStr & agcurTintai & ","
	xStr = xStr & agintTenpoKbn & ","
	xStr = xStr & agintTenpoTankaTekiyoKbn & ","
	xStr = xStr & agintHattyuKbn & ","
'*** Rev.1.1.0 Begin ***	
	xStr = xStr & agintJidoHatyu & ","
'	xStr = xStr & "'" & agstrOpenDate & "',"
'	xStr = xStr & "'" & agstrASPITDate & "',"
'	xStr = xStr & "'" & apstrClose & "',"
'*** Rev.1.1.0 End ***	
	xStr = xStr & aglngOwnerCd & ","
	
	xStr = xStr & aglngZerKigyoCd & ","
	xStr = xStr & agintTrueFcKbn & ","	
	
	xStr = xStr & "'" & agstrUserID & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont
	
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		objConn.RollbackTrans
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
			
		if cstr(aglngLocalCd) = "0" then
			xStr = "DELETE FROM M_企業店舗別配置ﾌｧｲﾙ情報 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
		else
			xStr = "SELECT 配置ﾌｧｲﾙCD FROM M_企業店舗別配置ﾌｧｲﾙ情報 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			objRS.Open xStr,objConn,3,3
	
			if objRS.EOF then
				xStr = "INSERT INTO M_企業店舗別配置ﾌｧｲﾙ情報 VALUES (" 
				xStr = xStr & aglngKigyoCd & "," & aglngTenpoCd & "," & aglngLocalCd & ",'" 
				xStr = xStr & agstrUserID & "','" & FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss") & "')"
			else
				xStr = "UPDATE M_企業店舗別配置ﾌｧｲﾙ情報 SET 配置ﾌｧｲﾙCD = " & aglngLocalCd 
				xStr = xStr & ",ﾕｰｻﾞID = '" & agstrUserID & "'"
				xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' "
				xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			end if
			objRS.close
		end if
		objconn.execute xStr,apintRecCont
		if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
	
			xStr = "SELECT 店舗CD FROM M_店舗詳細 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			objRS.Open xStr,objConn,3,3
	
			if objRS.EOF then
				xStr = "INSERT INTO M_店舗詳細 (企業CD,店舗CD,ASPITﾃﾞｰﾀ開始日付,ASPITﾃﾞｰﾀ終了日付,自社管理店舗CD,ﾕｰｻﾞID,更新日付) VALUES (" 
				xStr = xStr & aglngKigyoCd & "," & aglngTenpoCd & ",'" & agstrOpenDate & "','"  & apstrClose & "',"
				xStr = xStr & aglngJisyaCd & ",'" & agstrUserID & "','" & FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss") & "')"
			else
				xStr = "UPDATE M_店舗詳細 SET "
				xStr = xStr & " ASPITﾃﾞｰﾀ開始日付 = '" & agstrOpenDate & "'"
				xStr = xStr & ",ASPITﾃﾞｰﾀ終了日付 = '" & apstrClose & "'"
				xStr = xStr & ",自社管理店舗Cd = " & aglngJisyaCd
				xStr = xStr & ",ﾕｰｻﾞID = '" & agstrUserID & "'"
				xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' "
				xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			end if
			objconn.execute xStr,apintRecCont

			if err<>0 then
				'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示
                '-----------------------------------------------------------------------------------
 		        xStr = "INSERT INTO M_緊急連絡先_企業 (" 
	            xStr = xStr & "企業名,企業CD,店舗CD,店舗名称,店舗ｶﾅ名称,"
	            xStr = xStr & "店長名,郵便番号,所在地1,所在地2,電話番号,担当者,FAX,ﾒｰﾙｱﾄﾞﾚｽ"
	            xStr = xStr & ") VALUES ("
		        xStr = xStr & "'" &Session("WK_ComName") & "','" & aglngKigyoCd & "','" & aglngTenpoCd & "','" & agstrTenpoNm & "','"  & agstrTenpoKana & "',"
	            xStr = xStr & "'" & agstrTenchoNm & "',"
	            xStr = xStr & "'" & agstrPostNo & "',"
	            xStr = xStr & "'" & agstrAddress1Nm & "',"
	            xStr = xStr & "'" & agstrAddress2Nm & "',"
	            xStr = xStr & "'" & agstrEmTelNo & "',"
	            xStr = xStr & "'" & agstrEmTantou & "',"
	            xStr = xStr & "'" & agstrEmFaxNo & "',"
	            xStr = xStr & "'" & agstrEmMail & "')"


		        objconn.execute xStr,apintRecCont

		        if err<>0 then
  		            'ﾒｯｾｰｼﾞ表示
				    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				    call asDisplayMsg(99)
				    objConn.RollbackTrans
			    else
				    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				    'ﾒｯｾｰｼﾞ表示
				    'call asDisplayMsg(4)
				    objConn.CommitTrans
                    objRS.close
                end if
			end if
       end if
    end if

    'PM_請求システム連携_請求階層2プロシージャ実行
    If Not(afProcedureSeikyuKaiso2()) Then
        call asDisplayMsg(99)
        Exit sub
	End If


    '------------ ASPITからのお知らせを自動登録するにチェックが入っている場合、登録処理を実行 ------------
    If agstrJidoToroku <> "" then
        retAspit = aspitinfo(4,aglngKigyoCd,Session("WK_ComName"),aglngTenpoCd,agstrTenpoNm,agstrEmFaxNo,agstrEmTantou,agstrEmTelNo,agstrEmMail,1)

        If retAspit = 0 Then
 
        ElseIf retAspit = 1 Then
            'ﾒｯｾｰｼﾞ表示
            call asDisplayMsg(16)    
            exit sub
        ElseIf retAspit = 2 Then
            'ﾒｯｾｰｼﾞ表示
            call asDisplayMsg(14)    
            exit sub
        End If
    End If
	
    call asDisplayMsg(4)

    'データベース接続解除
	call cfCloseDatabase

End sub
%>

<%
function afProcedureSeikyuKaiso2()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKaiso2()
'*  機能概要    : プロシージャ実行して(aspitdbext2012.aspit_seikyu.dbo.M_請求階層2)データ更新
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
	Dim xSql
	Dim apstrDetail

    afProcedureSeikyuKaiso2 = false

    On Error Resume Next

    'プロシージャを実行
    xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求階層2] "
	xSql = xSql & " @numUserKbn=3"
	xSql = xSql & ",@numKaisou1Cd=" &aglngKigyoCd 
    xSql = xSql & ",@numKaisou2Cd=" &aglngTenpoCd 

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
		apstrDetail = "afProcedureSeikyuKaiso2(meisai.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
        Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求階層2]の再実行が必要です。【SQL】："& xSql)
		apintErrCd = 99
		Exit Function
	End If

    afProcedureSeikyuKaiso2 = true

End function
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/01 Ver 001 版数を001とする  by 東嶋
'*			  : Rev 13.07.17 自社管理店舗CDの追加(アイビー)   by 安田
'************************************************************************
	Dim apintRecCont	'更新レコード件数
on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	objConn.BeginTrans
	
	xStr ="DELETE from M_店舗" 
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	'データ削除
	objConn.execute xStr,apintRecCont
		
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		objConn.RollbackTrans
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		xStr = "DELETE FROM M_企業店舗別配置ﾌｧｲﾙ情報 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
		objConn.execute xStr,apintRecCont
		if err<>0 then
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			call asDisplayMsg(99)
			objConn.RollbackTrans
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			'ﾒｯｾｰｼﾞ表示
			xStr = "DELETE FROM M_店舗詳細 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			objConn.execute xStr,apintRecCont
			if err<>0 then
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				objConn.RollbackTrans
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾒｯｾｰｼﾞ表示				

                '  ---------- M_緊急連絡先_企業 の削除 ----------
			    xStr = "DELETE FROM M_緊急連絡先_企業 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			    objConn.execute xStr,apintRecCont
			    if err<>0 then
				    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				    'ﾒｯｾｰｼﾞ表示
				    call asDisplayMsg(99)
				    objConn.RollbackTrans
                else
				    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				    'ﾒｯｾｰｼﾞ表示				

                    ' ---------- M_店舗_申請 の削除 ----------
			        xStr = "DELETE FROM M_店舗_申請 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
			        objConn.execute xStr,apintRecCont
			        if err<>0 then
				        CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				        'ﾒｯｾｰｼﾞ表示
				        call asDisplayMsg(99)
				        objConn.RollbackTrans
                    else
                        ' ---------- MT_店舗選択表示 の削除 ----------
			            xStr = "DELETE FROM MT_店舗選択表示 WHERE 表示企業CD = " & aglngKigyoCd
			            objConn.execute xStr,apintRecCont
			            if err<>0 then
				            CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				            'ﾒｯｾｰｼﾞ表示
				            call asDisplayMsg(99)
				            objConn.RollbackTrans
                        else
				            CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				            'ﾒｯｾｰｼﾞ表示				

                            ' ---------- MT_店舗選択表示_See の削除 ----------
                             
			                xStr = "DELETE 削除対象 FROM MT_店舗選択表示_See 削除対象"
			                xStr = xStr & " INNER JOIN MT_店舗選択表示_See 削除KEY"
			                xStr = xStr & " ON 削除対象.ﾛｸﾞｵﾝ企業CD = 削除KEY.ﾛｸﾞｵﾝ企業CD"
			                xStr = xStr & " WHERE 削除KEY.表示企業CD = " & aglngKigyoCd & " and 削除KEY.表示店舗CD = " & aglngTenpoCd
			                objConn.execute xStr,apintRecCont
			                if err<>0 then
				                CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				                'ﾒｯｾｰｼﾞ表示
				                call asDisplayMsg(99)
				                objConn.RollbackTrans
                            else
				                CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				                'ﾒｯｾｰｼﾞ表示				

                                ' ---------- MT_店舗選択表示_Sor の削除 ----------
			                    xStr = "DELETE 削除対象 FROM MT_店舗選択表示_Sor 削除対象"
								xStr = xStr & " INNER JOIN MT_店舗選択表示_Sor 削除KEY"
								xStr = xStr & " ON 削除対象.ﾛｸﾞｵﾝ企業CD = 削除KEY.ﾛｸﾞｵﾝ企業CD"
								xStr = xStr & " WHERE 削除KEY.表示企業CD = " & aglngKigyoCd & " and 削除KEY.表示店舗CD = " & aglngTenpoCd
			                    objConn.execute xStr,apintRecCont
			                    if err<>0 then
				                    CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				                    'ﾒｯｾｰｼﾞ表示
				                    call asDisplayMsg(99)
				                    objConn.RollbackTrans
                                else
				                    CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				                    'ﾒｯｾｰｼﾞ表示				

                                    ' ---------- MT_店舗選択表示_Svr の削除 ----------
									xStr = "DELETE 削除対象 FROM MT_店舗選択表示_Svr 削除対象"
									xStr = xStr & " INNER JOIN MT_店舗選択表示_Svr 削除KEY"
									xStr = xStr & " ON 削除対象.ﾛｸﾞｵﾝ企業CD = 削除KEY.ﾛｸﾞｵﾝ企業CD AND 削除対象.ﾛｸﾞｵﾝﾕｰｻﾞID = 削除KEY.ﾛｸﾞｵﾝﾕｰｻﾞID"
									xStr = xStr & " WHERE 削除KEY.表示企業CD = " & aglngKigyoCd & " AND 削除KEY.表示店舗CD = " & aglngTenpoCd
			                        objConn.execute xStr,apintRecCont
			                        if err<>0 then
				                        CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				                        'ﾒｯｾｰｼﾞ表示
				                        call asDisplayMsg(99)
				                        objConn.RollbackTrans
                                    else                                   
				                        CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				                        'ﾒｯｾｰｼﾞ表示				
				                        call asDisplayMsg(5)
				                        objConn.CommitTrans
                                    end if
                                end if 
                            end if 
                        end if
                    end if       
                end if
			end if
		end if
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asChgData()
'************************************************************************
'*  関数名　　: asChgData() 
'*  版数　　　: 001
'*  機能概要　: データの変換(登録/更新時)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************

	'組織上位CDﾁｪｯｸ
	if aglngJouiCd="NOSELECT" then
		aglngJouiCd=0
	end if
	'組織下位CDﾁｪｯｸ
	if aglngKaiCd="NOSELECT" then
		aglngKaiCd=0
	end if

end sub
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : 2011/05/18 Ver 003 ASPIT請求2対応   by 木下
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "業態マスタが登録されていません"
	case 2
		apstrMsg = "地区マスタが登録されていません"
	case 3
		apstrMsg = "組織下位マスタが登録されていません"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "店舗コード「" & aglngTenpoCd & "」は登録済みです"
	case 8
		apstrMsg = "店舗コード「" & aglngTenpoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 9
		apstrMsg = "組織上位コード「" & aglngJouiCd & "」は、他のユーザにより<br>	データが削除されています"
	case 10
		apstrMsg = "組織下位コード「" & aglngKaiCd & "」は、他のユーザにより<br>	データが削除されています"
	case 11
		apstrMsg = "業態コード「" & aglngGyotaiCd & "」は、他のユーザにより<br>	データが削除されています"
	case 12
		apstrMsg = "地区コード「" & aglngTikuCd & "」は、他のユーザにより<br>	データが削除されています"
	case 13
		apstrMsg = "FCｵｰﾅｰ企業コード「" & aglngOwnerCd & "」は、他のユーザにより<br>	データが削除されています"
	case 14
		apstrMsg = "登録が終了しました"
        apstrMsg = apstrMsg & "<br>お知らせテーブルへの登録は出来ませんでした"
	case 15
		apstrMsg = "更新が終了しました"
        apstrMsg = apstrMsg & "<br>お知らせテーブルへの登録は出来ませんでした"
	case 16
		apstrMsg = "登録が終了しました"
        apstrMsg = apstrMsg & "<br>ユーザが存在しないため、お知らせ登録処理は行われませんでした"
	case 17
		apstrMsg = "更新が終了しました"
        apstrMsg = apstrMsg & "<br>ユーザが存在しないため、お知らせ登録処理は行われませんでした"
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
	if apintMsgCd=7 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidTenCd" value="<% = aglngTenpoCd %>">
					<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>">
                    <input type="hidden" name="hidHanei" value="<% = agintHanei %>">
                    <input type="hidden" name="hidBackflg" value="<% = agintBackflg %>">
                    <input type="hidden" name="hidTenCdSin" value="<% = agstrTenpoCdSin %>">
                    <input type="hidden" name="hidReflectUpdatedFlg" value="<% = agintReflectUpdatedFlg %>">
                    <input type="hidden" name="hidShinseiChk" value="<% = agintShinseiChk %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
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
<%
Sub asMakeMonth(asMonthValue)
'************************************************************************
'*  関数名　　: Sub asMakeMonth() 
'*  版数　　　: 1.0.0
'*  機能概要　: 月リストボックスの内容設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/11 Rev 1.0.0 新規作成 By J.Yamaguchi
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
'*  更新履歴　: 2002/06/11 Rev 1.0.0 新規作成 By J.Yamaguchi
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
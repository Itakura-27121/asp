<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 明細部JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.1.5 新規作成 by 西野
'*              : Rev 12.10.27 時間は小数第3位で四捨五入するように修正 by 神田
'*              : Rev 15.8.18  勤怠入力強制更新仕様変更対応で強制更新時の確認メッセージを修正 by 吉村
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.1 店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*              : Rev 16.5.31 60進表示の不具合対応 by 福岡
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェック追加対応 by 吉村
'*              : Rev 17.10.10【保守対応】勤怠日跨ぎの場合に出勤時間と休憩時間の比較が誤っている不具合修正 by 末永
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************
%>

<%
Sub asMeisaiJavaScript()
'************************************************************************
'*  関数名      : Sub asMeisaiJavaScript()
'*  機能概要    : 明細画面のJavaScript作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.1.5 新規作成 by 西野
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.1 店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*              : Rev 16.5.31 60進表示の不具合対応 by 福岡
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータチェック追加対応 by 吉村
'*              : Rev 17.10.10【保守対応】勤怠日跨ぎの場合に出勤時間と休憩時間の比較が誤っている不具合修正 by 末永
'************************************************************************

	Call cfTextFormatNumber() 'カンマ編集用
    Call csCommonAjaxWaitHtml2

	Call csRoundNumber()

%>
<script Language="JavaScript">
<!--

<%
	Call csFuncIsNumeric  '数値チェック
	Call csFuncIsNumeric2 '数値チェック
	Call csFuncChkDate    '日付の妥当チェック

%>
        
//=======================================================================
//  機能概要      : 初期表示 
//=======================================================================
$(function(){
	
	//ﾍｯﾀﾞｰ項目の表示
	afGetHedder(0,0);
	
	//ｺﾏﾝﾄﾞﾎﾞﾀﾝの表示
	var xUpdDispFlg;
	if (<%=CLng(apKintaiData(50,0))%>==1){
		xUpdDispFlg	= 1
	}else{
		xUpdDispFlg	= 0
	}
	asDisplayCommand(1,xUpdDispFlg,1);
	asjInitialize(true);
    //空白divの縦幅設定
	$('#divMeisaiTblNull').height($('#divKensakuList').height()+100);
	$('#divMeisaiTblNull').show();
			    
})

//=======================================================================
//  機能概要　　  : 勤務区分設定
//=======================================================================
function asSetKinmuKbn(xIdx) 
{
	
	$("#hidselKinmuKbn" + xIdx).val($("#idKinmuKbn" + xIdx).val());
	
}

//=======================================================================
//  機能概要      : 応援入力ﾚｲﾔ表示処理
//  引数          : vFirst：初期表示時フラグ
//=======================================================================
function asjInitialize(vFirst) {
	
<% If cfEqAndroid2() Then 'Android2.x系の場合に処理の追加 %>
	
	cfPostOpenPopup = function() {

		/*ﾀｲﾄﾙ部*/
		$("#imgSearchLayer").hide();				
		/*検索条件*/
		$("#divTitleBox1").hide();
		$("#idTenpoSelector").hide();
		$("#idBushoSelector").hide();
		$("#idKensakuY").hide();
		$("#idKensakuM").hide();
		$("#idKensakuD").hide();
		$("#txtSyainCd").hide();
		/*明細*/
		$("#Shiftbar").hide();
		$("#Hedderbar").hide();
		$("#idHedder").hide();
		$("#tblMeisai").hide();
		
			
	};
	cfPreClosePopup = function() {
		/*ﾀｲﾄﾙ部*/
		$("#imgSearchLayer").show();
		/*検索条件*/
		$("#idTenpoSelector").show();
		$("#idBushoSelector").show();
		$("#idKensakuY").show();
		$("#idKensakuM").show();
		$("#idKensakuD").show();
		$("#txtSyainCd").show();
		/*明細*/
		$("#Shiftbar").show();
		$("#Hedderbar").show();
		$("#idHedder").show();
		$("#tblMeisai").show();
		
	};
<% END IF %>
}

//=======================================================================
//  機能概要      : 応援入力ﾚｲﾔ表示処理
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function asjOpenOuenNyuryoku(xIdx) {
	/*画面に入るように調整 明細TBL幅+明細TBL位置-応援ﾚｲﾔ幅-微調整分*/
	var jPosition = $("#tblMeisai").position();
	var jWidth = (jPosition.left + $("#tblMeisai").width() - 850 - 100 ) ;
    
	$("#divOuenNyuryoku").css({'left': + jWidth + 'px'})
	$("#divOuenNyuryoku").html("");
   
	var xDataMap = {
	     ShoriMode		: 0
		,SessionId      : $("#hidSessionId").val()
		,CreateDate     : $("#hidCreateDate").val()
		,KigyoCd        : $("#selKigyo").val()
		,TenpoCd        : $("#hidTenpo").val()
		,SyainCd        : $("#hidSyainCd" + xIdx).val()
		,YMD            : $("#hidYMD" + xIdx).val()
		,Control        : $("#hidControl" + xIdx).val()
		,SyainTenpoCd   : $("#hidShainTenpo" + xIdx).val()
		,SyainBusyoCd   : $("#hidShainBusyo" + xIdx).val()
		,RndSyukkin     : $("#hidRndSyukkin" + xIdx).val()
		,RndTaikin      : $("#hidRndTaikin" + xIdx).val()
		,MeisaiIndex    : xIdx
		,OnlyKigyoBusho : $("#idOnlyKigyoBusho").val()
	}

	csAspitLoad({
	    selector   : "#divOuenNyuryoku"
        ,name       : "asjOpenOuenNyuryoku"
        ,url        : "../tbf050/ouen.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) {
	        // 通信成功
	        cfOpenPopup("divOuenNyuryoku");
	}
        ,error      : function(responseText, textStatus, jqXHR) {
           alert("非同期通信に失敗しました");
        }
    });
}

//=======================================================================
//  機能概要      : ｼﾌﾄ反映ﾎﾞﾀﾝ押下
//=======================================================================
function afShiftHanei()
{
	if(confirm("シフトデータを反映します(入力済み勤怠データには反映しません)。\nよろしいですか？")){
	    //ｺﾏﾝﾄﾞﾎﾞﾀﾝの非表示
		asDisplayCommand(0,1,1);
		setTimeout("getShiftData(0)",1000);
	}else{return false;}
}

//=======================================================================
//  機能概要      : ｼﾌﾄ上書反映ﾎﾞﾀﾝ押下
//=======================================================================
function afShiftUwagakiHanei()
{
	if(confirm("シフトデータを反映します(入力済み勤怠データを含みます)。\nよろしいですか？")){
	    
	    //ｺﾏﾝﾄﾞﾎﾞﾀﾝの非表示
		asDisplayCommand(0,1,1);
		setTimeout("getShiftData(1)",1000);
	}else{return false;}
}

//=======================================================================
//  機能概要      : ｼﾌﾄ反映処理
//  引数          : xFlg:0[ｼﾌﾄ反映] 1[ｼﾌﾄ上書反映]
//=======================================================================
function getShiftData(xFlg)
{
	var xKintaiCnt;
	var xDataMap = {
	     ShiftFlg             : xFlg
		,SessionId            : $("#hidSessionId").val()
		,CreateDate           : $("#hidCreateDate").val()
		,RowIndex             : $("#hidDataCnt").val()
		,ShifFlg              : xFlg
		,KigyoCd              : $("#selKigyo").val()
		,TenpoCd              : $("#hidTenpo").val()
		,rdoKensaku           : frmUpdate.hidrdoKensaku.value
		<% Dim xIdx
        For xIdx = 0 To apKintaiDataCnt-1 %>
        ,SyainCd<%=xIdx%>     : $("#hidSyainCd<%=xIdx%>").val()
        ,YMD<%=xIdx%>         : $("#hidYMD<%=xIdx%>").val()
        ,KinmuKbn<%=xIdx%>    : $("#idKinmuKbn<%=xIdx%>").val()
        <% Next %>
	}

    csAspitLoad({
        selector   : "#divWorkShift"
        ,name       : "getShiftData"
        ,url        : "../tbf050/shiftdata.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            <% For xIdx = 0 To apKintaiDataCnt-1 %>
            //入力制御無し かつ ｼﾌﾄ反映有 の場合反映対象
				if ($("#hidControl<%=xIdx%>").val()==0 && $("#hidShift<%=xIdx%>").val()==1){	           
				    //ｼﾌﾄ反映で、勤務区分が公休ﾃﾞｰﾀであれば反映 またｼﾌﾄ上書反映は反映 
					if (xFlg == 0 && $("#idKinmuKbn<%=xIdx%>").val()!= "21"){
					}else{    
					    //勤怠ﾃﾞｰﾀが存在すれば反映
					    xKintaiCnt = $(responseText).find("#hidKintaiCnt<%=xIdx%>").val();
					    if (xKintaiCnt=="1"){
					        //値の反映
					        $("#idKinmuKbn<%=xIdx%>").val($(responseText).find("#hidKinmuKbn<%=xIdx%>").val());
					        $("#txtSyukkin<%=xIdx%>").val($(responseText).find("#hidSyukkin<%=xIdx%>").val());
					        $("#txtTaikin<%=xIdx%>").val($(responseText).find("#hidTaikin<%=xIdx%>").val());
					        $("#txtRest1S_<%=xIdx%>").val($(responseText).find("#hidRest1S_<%=xIdx%>").val());
					        $("#txtRest1E_<%=xIdx%>").val($(responseText).find("#hidRest1E_<%=xIdx%>").val());
					        $("#txtRest2S_<%=xIdx%>").val($(responseText).find("#hidRest2S_<%=xIdx%>").val());
					        $("#txtRest2E_<%=xIdx%>").val($(responseText).find("#hidRest2E_<%=xIdx%>").val());
					        $("#txtRest3S_<%=xIdx%>").val($(responseText).find("#hidRest3S_<%=xIdx%>").val());
					        $("#txtRest3E_<%=xIdx%>").val($(responseText).find("#hidRest3E_<%=xIdx%>").val());

					        //文字色の反映
					        $("#txtSyukkin<%=xIdx%>").addClass("font_red");
					        $("#txtTaikin<%=xIdx%>").addClass("font_red");
					        $("#txtRest1S_<%=xIdx%>").addClass("font_red");
					        $("#txtRest1E_<%=xIdx%>").addClass("font_red");
					        $("#txtRest2S_<%=xIdx%>").addClass("font_red");
					        $("#txtRest2E_<%=xIdx%>").addClass("font_red");
					        $("#txtRest3S_<%=xIdx%>").addClass("font_red");
					        $("#txtRest3E_<%=xIdx%>").addClass("font_red");
					            afSaikeisan(<%=xIdx%>);
					    }
									
					    //応援ﾃﾞｰﾀが存在すれば反映
					    if ($("#hidShiftCnt<%=xIdx%>").val()== "1"){
					        $("#imgOuen_<%=xIdx%>").html("有");
					        $("#imgOuen_<%=xIdx%>").removeClass("font_blue");
					        $("#imgOuen_<%=xIdx%>").addClass("font_red");
					     }
					 }
		        }
            <% Next %>
            }
    });
    
    //ｺﾏﾝﾄﾞﾎﾞﾀﾝの表示
	asDisplayCommand(1,1,1);

}

//=======================================================================
//  機能概要      : ﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
//=======================================================================
function asChangeHedderDisplay(){
	if (document.getElementById('idHedder').style.display == 'none'){
		//表示させる
		asSetHedderDisplay(1);
	}else{
		//非表示にする
		asSetHedderDisplay(0);
	}
}

//=======================================================================
//  機能概要      : 明細部ﾒｯﾀﾞｰ表示･非表示切替
//=======================================================================
function asSetHedderDisplay(vFlg){
	if (vFlg == 0){
		document.getElementById('idHedder').style.display = 'none';
		//画像はOPENの画像に
		document.imgHedder.src = '<%=G_CON_IMG_BTN_MAXIMIZE_TB%>'
		document.imgHedder.alt = 'ヘッダを表示します'
		//空白divを非表示にする
		$('#divMeisaiTblNull').show();
		
	}else{
		document.getElementById('idHedder').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgHedder.src = '<%=G_CON_IMG_BTN_MINIMIZE_TB%>'
		document.imgHedder.alt = 'ヘッダを非表示にします'
		//空白divを非表示にする
		$('#divMeisaiTblNull').hide();
	}
}

//=======================================================================
//  機能概要      : 再計算ﾎﾞﾀﾝ押下時
//=======================================================================
function afGetHedder(vFlg,vIdx)
{

	if ($("hidrdoKensaku").val() > "1" ){
		return;
	}
	
	//再計算ﾎﾞﾀﾝ制御・Waite画像表示
	frmUpdate.imgGetHedder.disabled=true;
	asDisplayWait(1);
		
    //計算処理
	if (vFlg==0){
		afGetTotal(); //検索実行時はまたない
	}else{
		afSaikeisan(vIdx);
		setTimeout("afGetTotal('1')",1000);
	}
	
}

//=======================================================================
//  機能概要      : ﾍｯﾀﾞｰ計算処理
//=======================================================================
function afGetTotal(vGetHedderFlg){
var xIdx
var xSyukkinCnt =0;
var xErrCnt =0;
var vSuStr
var xWork =0;
var xTan1 =0;
var xTan2 =0;
var xTan3 =0;
var xTan4 =0;
var xCnt1 =0;
var xCnt2 =0;
var xCnt3 =0;
    
    //再計算ﾎﾞﾀﾝ押下時のみ以下取得値ｾｯﾄ
	if(vGetHedderFlg=="1"){
	  
	    $("#idSu").html($("#hidSyukkinnCnt").val());                 //出勤人数
	    $("#idErr").html($("#hidErrorCnt").val());                   //ｴﾗｰ件数
		$("#idCnt1").html($("#hidCnt1Total").val());                 //ｶｳﾝﾄ1
		$("#idCnt2").html($("#hidCnt2Total").val());                 //ｶｳﾝﾄ2
		$("#idCnt3").html($("#hidCnt3Total").val());                 //ｶｳﾝﾄ3
	    
	    if ($("#hidJikanHyojiHouhou0").val() == "<%=P_CON_JIKAN_HYOUKI_60%>") {
	        xTan1 = Number($("#hidTan1Total").val());
	        xTan2 = Number($("#hidTan2Total").val());
	        xTan3 = Number($("#hidTan3Total").val());
	        xTan4 = Number($("#hidTan4Total").val());
	        xWork = Number(xTan1) + Number(xTan2) + Number(xTan3) + Number(xTan4);
	        $("#idTan1").html(afFmt60Data(String(xTan1)),1);              //単価1時間
		    $("#idTan2").html(afFmt60Data(String(xTan2)),1);              //単価2時間
		    $("#idTan3").html(afFmt60Data(String(xTan3)),1);              //単価3時間
		    $("#idTan4").html(afFmt60Data(String(xTan4)),1);              //単価4時間
		    $("#idWork").html(afFmt60Data(String(xWork)),1);              //実働時間
        } else {
	        xTan1 = Math.round(Number($("#hidTan1Total").val())*100)/100;
	        xTan2 = Math.round(Number($("#hidTan2Total").val())*100)/100;
	        xTan3 = Math.round(Number($("#hidTan3Total").val())*100)/100;
	        xTan4 = Math.round(Number($("#hidTan4Total").val())*100)/100;
	        xWork = Math.round((Number(xTan1) + Number(xTan2) + Number(xTan3) + Number(xTan4))*100)/100;
	        $("#idTan1").html(cfFmtPoint(String(xTan1),2));              //単価1時間
		    $("#idTan2").html(cfFmtPoint(String(xTan2),2));              //単価2時間
		    $("#idTan3").html(cfFmtPoint(String(xTan3),2));              //単価3時間
		    $("#idTan4").html(cfFmtPoint(String(xTan4),2));              //単価4時間
		    $("#idWork").html(cfFmtPoint(String(xWork),2));              //実働時間
		}

/*20120226西野add-sta 再計算処理が遅いので処理方法変更*/			
		/*
		for (xIdx=0;xIdx < frmUpdate.hidDataCnt.value;xIdx++){
		*/  
		    /*①出勤人数・ｴﾗｰ件数取得*/
		    //勤務区分の種別(出勤 OR 退勤)を取得
		/*
			vSuStr = $("#idKinmuKbn" + xIdx).val();
			vSuStr = vSuStr.substring(2,1);
		*/
			//出勤者ｶｳﾝﾄ：勤務区分の種別が出勤
	    /*
			if (vSuStr==0){0
				xSyukkinCnt++;} 
        */
			//ｴﾗｰｶｳﾝﾄ：勤務区分の種別が出勤で実労働時間が0の場合/勤務区分の種別が欠勤で出勤・退勤・休憩項目に入力がある場合
        /*
		    if ($("#hidError" + xIdx).val()==1){
				xErrCnt++;}
        */
        	/*②実労働時間・単価1～単価4を取得*/
		/*
			xTan1=Number(xTan1)+Number($("#hidTan1" + xIdx).val());
			xTan2=Number(xTan2)+Number($("#hidTan2" + xIdx).val());
			xTan3=Number(xTan3)+Number($("#hidTan3" + xIdx).val());
			xTan4=Number(xTan4)+Number($("#hidTan4" + xIdx).val());
        */
			/*③ｶｳﾝﾄ1～3を取得*/
	    /* 
			xCnt1 += Number($("#txtCnt1_" + xIdx).val());
			xCnt2 += Number($("#txtCnt2_" + xIdx).val());
			xCnt3 += Number($("#txtCnt3_" + xIdx).val());
		  
		}
	
		xWork=Math.round((xTan1 + xTan2 + xTan3 + xTan4)*100)/100;
		*/	
		/*取得値をｾｯﾄ*/
		/*
		$("#idSu").html(xSyukkinCnt)                  ; //出勤人数 
		$("#idErr").html(xErrCnt)                     ; //ｴﾗｰ件数
		$("#idWork").html(cfFmtPoint(String(xWork),2)); //実働時間
		$("#idTan1").html(cfFmtPoint(String(xTan1),2)); //単価1時間
		$("#idTan2").html(cfFmtPoint(String(xTan2),2)); //単価2時間
		$("#idTan3").html(cfFmtPoint(String(xTan3),2)); //単価3時間
		$("#idTan4").html(cfFmtPoint(String(xTan4),2)); //単価4時間
		$("#idCnt1").html(xCnt1)                      ; //ｶｳﾝﾄ1
		$("#idCnt2").html(xCnt2)                      ; //ｶｳﾝﾄ2
		$("#idCnt3").html(xCnt3)                      ; //ｶｳﾝﾄ3
		*/
/*20120226西野add-end*/		
	}
	
	//応援出人数・応援入人数を取得
	if ($("#hidTenpo").val()==0){
		$("#idOuenIn").html(" --- ");
		$("#idOuenOut").html(" --- ");
	}else{

	    var xDataMap = {
	        SessionId      : $("#hidSessionId").val()
            ,CreateDate     : $("#hidCreateDate").val()
            ,KigyoCd        : $("#selKigyo").val()
            ,TenpoCd        : $("#hidTenpo").val()
            ,BusyoCd        : $("#selBusho").val()
	    }

	    csAspitLoad({
	        selector   : "#divWorkOuenCnt"
            ,name       : "afGetTotal"
            ,url        : "../tbf050/ouencount.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                var xlngResultCode = $("#lngResultCode_ouencount").val() - 0;
                if (xlngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                $("#idOuenIn").html($(responseText).find("#hidOuenIn").val());
                $("#idOuenOut").html($(responseText).find("#hidOuenOut").val());
                } else {
                    $("#idOuenIn").html("");
                    $("#idOuenOut").html("");
                    switch (xlngResultCode) {
                    case 88:
                        //パラメータチェックエラー・alert後画面遷移
                        asOnErrorParameterError(MSG_ERR022, MSG_ERR023);
                        break;
                    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                        //リトライ可・・・既存互換として何もしない
                        break;
                    case <% cwStr(G_CON_RESULT_CODE_NG) %>:
                        //ＮＧ時・・・既存互換として何もしない
                        break;
                    }
                }
            }
            ,error      : function(responseText, textStatus, jqXHR) {
            }
	    });
    }
   
   asDisplayWait(0);
   frmUpdate.imgGetHedder.disabled=false;
    
}

//=======================================================================
//  機能概要      : ｶｳﾝﾄ1～3 数値ﾁｪｯｸ
//  引数          : xObject：ｵﾌﾞｼﾞｪｸﾄ
//=======================================================================
function afChkCnt(xObject,xCntN,xIdx) {

	if (csFuncIsNumeric(xObject)==false){
		xObject.value = "";
		xObject.select();
		xObject.focus();
		return false;
	}
	afCntTotal(xCntN,xIdx);
}

//=======================================================================
//  機能概要      : ｶｳﾝﾄ1～3 合計値集計
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afCntTotal(xCntN,xIdx) {
var xCntB = Number($("#hidCntB" + xCntN + "_" + xIdx).val())
var xCntA = $("#txtCnt" + xCntN + "_" + xIdx).val()
	
	if(isNaN(xCntA)){
		xCntA=0;
	}else{
		xCntA=Number(xCntA);
	}

	$("#hidCnt" + xCntN + "Total").val(Number($("#hidCnt" + xCntN + "Total").val()) - xCntB + xCntA);
	$("#hidCntB" + xCntN + "_" + xIdx).val(xCntA);
	
}

//=======================================================================
//  機能概要      : 確認ﾁｪｯｸﾎﾞｯｸｽ押下時
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afChangeKakunin(xIdx){

	if ($("#idKakunin" + xIdx).checked()){
		$("#hidKakunin" + xIdx).val(1);
	}else{
		$("#hidKakunin" + xIdx).val(0);}
}

//=======================================================================
//  機能概要      : 勤務区分の自動ｾｯﾄ処理
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afKbnSet(xIdx)
{
var xSyubetu
    
    //出勤・退勤に入力値がある場合、勤務区分が休暇の場合は通常(種別:0)に自動ｾｯﾄ
	if ($("#txtSyukkin" + xIdx).val()!="" && $("#txtTaikin" + xIdx).val()!=""){
		xSyubetu = $("#idKinmuKbn" + xIdx).val();
		xSyubetu = xSyubetu.substring(2,1);
		if (xSyubetu==1){
		$("#idKinmuKbn" + xIdx).val("00");
		$("#hidSyubetu" + xIdx).val(0);
		$("#hidSyukkinnCnt").val(Number($("#hidSyukkinnCnt").val()) + 1 );
		}
	}

	//出勤・退勤に入力値がないかつ応援ﾃﾞｰﾀが無い場合、勤務区分が出勤の場合は公休(種別:1)に自動ｾｯﾄ
	if ($("#txtSyukkin" + xIdx).val()=="" && $("#txtTaikin" + xIdx).val()==""){
		xSyubetu = $("#idKinmuKbn" + xIdx).val();
		xSyubetu = xSyubetu.substring(2,1);
		if (xSyubetu==0 && $("#imgOuen_" + xIdx).html()!="有"){
		$("#idKinmuKbn" + xIdx).val("21");
		$("#hidSyubetu" + xIdx).val(1);
		$("#hidSyukkinnCnt").val(Number($("#hidSyukkinnCnt").val()) - 1 );
		}
	}
	
}

//=======================================================================
//  機能概要      : 勤務時間再計算(入力項目変更時)
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afSaikeisan(xIdx)
{

	if (xIdx+""==""){return}
	if (afRestChk(xIdx)==false){afDefaultSet(xIdx);return}
	// 単価時間計算変更
	if (afSetTankaTimes(xIdx)==false){return}
	
	afSetDisplay(xIdx);
}

//=======================================================================
//  機能概要      : 入力項目妥当性ﾁｪｯｸ
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afRestChk(xIdx){

		//出退勤勤時間チェック
		if ($("#txtSyukkin" + xIdx).val()=="" && $("#txtTaikin" + xIdx).val()!=""){
			return false;
			}
		if ($("#txtSyukkin" + xIdx).val()!="" && $("#txtTaikin" + xIdx).val()==""){
			return false;
			}
		//休憩時間チェック			
		if ($("#txtRest1S_" + xIdx).val()=="" && $("#txtRest1E_" + xIdx).val()!=""){
			return false;
			}
		if ($("#txtRest1S_" + xIdx).val()!="" && $("#txtRest1E_" + xIdx).val()==""){
			return false;
			}
		if ($("#txtRest2S_" + xIdx).val()!="" && $("#txtRest1E_" + xIdx).val()==""){
			return false;
			}
		if ($("#txtRest2S_" + xIdx).val()=="" && $("#txtRest2E_" + xIdx).val()!=""){
			return false;
			}
		if ($("#txtRest2S_" + xIdx).val()!="" && $("#txtRest2E_" + xIdx).val()==""){
			return false;
			}
		if ($("#txtRest3S_" + xIdx).val()!="" && $("#txtRest2E_" + xIdx).val()==""){
			return false;
			}
		if ($("#txtRest3S_" + xIdx).val()=="" && $("#txtRest3E_" + xIdx).val()!=""){
			return false;
			}
		if ($("#txtRest3S_" + xIdx).val()!="" && $("#txtRest3E_" + xIdx).val()==""){
			return false;
			}
			
		//勤務区分が休暇だが、応援ﾃﾞｰﾀの登録がある場合
		var xSyubetu
		xSyubetu = $("#idKinmuKbn" + xIdx).val();
		xSyubetu = xSyubetu.substring(2,1);
		if (xSyubetu=="1" && $("#imgOuen_" + xIdx).html()=="有"){
			return false;
		}
					
		//勤務区分が出勤で出勤時間・退勤時間省略時
		if (xSyubetu =="0" && $("#txtSyukkin" + xIdx).val()=="" && $("#txtTaikin" + xIdx).val()==""){
			return false;
		}

		//データ妥当性チェック
		//休憩時間が勤務時間中かチェック
		if ($("#txtRest1S_" + xIdx).val() != ""){
			if (afInTime($("#txtSyukkin" + xIdx).val(),$("#txtTaikin" + xIdx).val(),$("#txtRest1S_" + xIdx).val(),$("#txtRest1E_" + xIdx).val()) == false){
				return false;
			}
		}
		if ($("#txtRest2S_" + xIdx).val() != ""){
			if (afInTime($("#txtSyukkin" + xIdx).val(),$("#txtTaikin" + xIdx).val(),$("#txtRest2S_" + xIdx).val(),$("#txtRest2E_" + xIdx).val()) == false){
				return false;
			}
		}
		if ($("#txtRest3S_" + xIdx).val() != ""){
			if (afInTime($("#txtSyukkin" + xIdx).val(),$("#txtTaikin" + xIdx).val(),$("#txtRest3S_" + xIdx).val(),$("#txtRest3E_" + xIdx).val()) == false){
				return false;
			}
		}
		//休憩時間が重複していないかチェック
		if ($("#txtRest1S_" + xIdx).val() != "" && $("#txtRest2S_" + xIdx).val() != ""){
			if (afInTime2($("#txtSyukkin" + xIdx).val(),$("#txtTaikin" + xIdx).val(),$("#txtRest1S_" + xIdx).val(),$("#txtRest1E_" + xIdx).val(),$("#txtRest2S_" + xIdx).val(),$("#txtRest2E_" + xIdx).val()) == false){
				return false;
			}
		}
		if ($("#txtRest2S_" + xIdx).val() != "" && $("#txtRest3S_" + xIdx).val() != ""){
			if (afInTime2($("#txtSyukkin" + xIdx).val(),$("#txtTaikin" + xIdx).val(),$("#txtRest2S_" + xIdx).val(),$("#txtRest2E_" + xIdx).val(),$("#txtRest3S_" + xIdx).val(),$("#txtRest3E_" + xIdx).val()) == false){
				return false;
			}
		}
		//休憩時間を順番に入力しているか？
		if (($("#txtRest1S_" + xIdx).val() == "") && 
				($("#txtRest2S_" + xIdx).val() != "" || $("#txtRest3S_" + xIdx).val() != "")){
			return false;
		}
		if ($("#txtRest2S_" + xIdx).val() == "" && $("#txtRest3S_" + xIdx).val() != ""){
			return false;
		}
		if ($("#txtRest2S_" + xIdx).val() == "" && $("#txtRest3S_" + xIdx).val() == ""){
			return true;
		}
		
}

//=======================================================================
//  機能概要      : 初期値ｾｯﾄ
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afDefaultSet(xIdx)
{

	$("#hidTan1" + xIdx).val(0);
	$("#hidTan2" + xIdx).val(0);
	$("#hidTan3" + xIdx).val(0);
	$("#hidTan4" + xIdx).val(0);
	$("#hidRest1" + xIdx).val(0);
	$("#hidRest2" + xIdx).val(0);
	$("#hidRest3" + xIdx).val(0);
	$("#hidWork" + xIdx).val(0);

	$("#hidRestFull1" + xIdx).val(0);
	$("#hidRestFull2" + xIdx).val(0);
	$("#hidRestFull3" + xIdx).val(0);
	$("#hidTanFull1" + xIdx).val(0);
	$("#hidTanFull2" + xIdx).val(0);
	$("#hidTanFull3" + xIdx).val(0);
	$("#hidTanFull4" + xIdx).val(0);
	
	afSetDisplay(xIdx);

}

//=======================================================================
//  機能概要      : 単価時間、実労働時間をｾｯﾄ
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afSetDisplay(xIdx)
{
/*20120226西野add-sta*/
var xTan1B
var xTan1A
var xTan2B
var xTan2A
var xTan3B
var xTan3A
var xTan4B
var xTan4A

    //単価1時間変更前
    xTan1B=$("#idTanka1" + xIdx).html();
    if ($("#hidJikanHyojiHouhou" + xIdx).val() == "<%=P_CON_JIKAN_HYOUKI_60%>") {
        xTan1B=afCngDecimalData(xTan1B);
    }

	if(isNaN(xTan1B)){
		xTan1B=0;
	}else{
		xTan1B=Number(xTan1B);
	}
    
    //単価1時間変更後
	xTan1A=$("#hidTan1" + xIdx).val();
	if(isNaN(xTan1A)){
		xTan1A=0;
	}else{
		xTan1A=Number(xTan1A);
	}

    //単価2時間変更前
	xTan2B=$("#idTanka2" + xIdx).html();
	if ($("#hidJikanHyojiHouhou" + xIdx).val() == "<%=P_CON_JIKAN_HYOUKI_60%>") {
	    xTan2B=afCngDecimalData(xTan2B);
	}
	if(isNaN(xTan2B)){
		xTan2B=0;
	}else{
		xTan2B=Number(xTan2B);
	}
    
    //単価2時間変更後
	xTan2A=$("#hidTan2" + xIdx).val();
	if(isNaN(xTan2A)){
		xTan2A=0;
	}else{
		xTan2A=Number(xTan2A);
	}
	
	//単価3時間変更前
	xTan3B=$("#idTanka3" + xIdx).html();
	if ($("#hidJikanHyojiHouhou" + xIdx).val() == "<%=P_CON_JIKAN_HYOUKI_60%>") {
	    xTan3B=afCngDecimalData(xTan3B);
	}
	if(isNaN(xTan3B)){
		xTan3B=0;
	}else{
		xTan3B=Number(xTan3B);
	}
    
    //単価3時間変更後
	xTan3A=$("#hidTan3" + xIdx).val();
	if(isNaN(xTan3A)){
		xTan3A=0;
	}else{
		xTan3A=Number(xTan3A);
	}
	
	//単価4時間変更前
	xTan4B=$("#idTanka4" + xIdx).html();
	if ($("#hidJikanHyojiHouhou" + xIdx).val() == "<%=P_CON_JIKAN_HYOUKI_60%>") {
	    xTan4B=afCngDecimalData(xTan4B);
	}
	if(isNaN(xTan4B)){
		xTan4B=0;
	}else{
		xTan4B=Number(xTan4B);
	}
    
    //単価4時間変更後
	xTan4A=$("#hidTan4" + xIdx).val();
	if(isNaN(xTan4A)){
		xTan4A=0;
	}else{
		xTan4A=Number(xTan4A);
	}


	$("#hidTan1Total").val(Number($("#hidTan1Total").val()) - xTan1B + xTan1A);	
	$("#hidTan2Total").val(Number($("#hidTan2Total").val()) - xTan2B + xTan2A);
	$("#hidTan3Total").val(Number($("#hidTan3Total").val()) - xTan3B + xTan3A);
	$("#hidTan4Total").val(Number($("#hidTan4Total").val()) - xTan4B + xTan4A);

/*20120226西野add-end*/

    //単価時間①～④をｾｯﾄ
	if ($("#hidJikanHyojiHouhou" + xIdx).val() == "<%=P_CON_JIKAN_HYOUKI_60%>") {
	    $("#idTanka1" + xIdx).html(afFmt60Data(String($("#hidTan1" + xIdx).val()),0));
	    $("#idTanka2" + xIdx).html(afFmt60Data(String($("#hidTan2" + xIdx).val()),0));
	    $("#idTanka3" + xIdx).html(afFmt60Data(String($("#hidTan3" + xIdx).val()),0));
	    $("#idTanka4" + xIdx).html(afFmt60Data(String($("#hidTan4" + xIdx).val()),0));
	    $("#idJitudo" + xIdx).html(afFmt60Data(String($("#hidWork" + xIdx).val()),0));
    } else {
	    $("#idTanka1" + xIdx).html(afFmtData(String($("#hidTan1" + xIdx).val()),2));
	    $("#idTanka2" + xIdx).html(afFmtData(String($("#hidTan2" + xIdx).val()),2));
	    $("#idTanka3" + xIdx).html(afFmtData(String($("#hidTan3" + xIdx).val()),2));
	    $("#idTanka4" + xIdx).html(afFmtData(String($("#hidTan4" + xIdx).val()),2));
	    $("#idJitudo" + xIdx).html(afFmtData(String($("#hidWork" + xIdx).val()),2));
	}

	var xSyubetu
	xSyubetu = $("#idKinmuKbn" + xIdx).val();
	xSyubetu = xSyubetu.substring(2,1);
	
/*20120226西野add-sta*/
　　/*出勤日数ｶｳﾝﾄ*/
	var xSyubetuA = Number($("#hidSyubetu" + xIdx).val()) //変更前
	var xSyubetuB = Number(xSyubetu)                      //変更後
	//変更前が出勤ならば、日数から減算
    if (xSyubetuA==0){
	    $("#hidSyukkinnCnt").val(Number($("#hidSyukkinnCnt").val()) - 1 );
    }
    //変更後が出勤ならば、日数に加算
	if (xSyubetuB==0){
	    $("#hidSyukkinnCnt").val(Number($("#hidSyukkinnCnt").val()) + 1 );
    }
    //隠し項目に現在の種別をｾｯﾄ
	$("#hidSyubetu" + xIdx).val(xSyubetuB);　
	
	/*ｴﾗｰ件数ｶｳﾝﾄ*/
	var xErrorA = $("#hidError" + xIdx).val() 
    if (xErrorA==1){
	    $("#hidErrorCnt").val(Number($("#hidErrorCnt").val()) - 1 );
    }
/*20120226西野add-end*/	

	//勤務区分(種別)が出勤で、実労働時間=0 または休暇で応援ﾃﾞｰﾀが登録されている場合ばｴﾗｰ
	if ((xSyubetu==0 && $("#hidWork" + xIdx).val()==0)||(xSyubetu==1 && $("#imgOuen_" + xIdx).html()=="有")){
		$("#hidError" + xIdx).val(1);
		$("#hidErrorCnt").val(Number($("#hidErrorCnt").val()) + 1 );
	}else{
	    $("#hidError" + xIdx).val(0);
	}
	
	//背景色をｾｯﾄ
	asSetBGColor(xIdx);

}

//=======================================================================
//  機能概要      : 小数桁ﾌｫｰﾏｯﾄ
//=======================================================================
function afFmtData(xValue,xKeta)
{
    if (xValue==0){
		return " ";}
	else{
		return cfFmtPoint(xValue,xKeta);}
}

//=======================================================================
//  機能概要      : 60進数ﾌｫｰﾏｯﾄ
//=======================================================================
function afFmt60Data(xValue, x0Disp)
{
    var Keisan=0;
    var Keisan_Fix = Math.floor(xValue);

    var Keisan_60 = 0;

    if (xValue==0){
        if (x0Disp == '0') {
            return " ";
        }else{
            return "0:00"
        }
    }else{
        Keisan_60 = ((xValue - Keisan_Fix) * 0.6).toFixed(2);
        if (Keisan_60 == "0.60"){
            Keisan = Math.round(xValue * 10) / 10;
            Keisan_Fix = Keisan;
            Keisan = Keisan.toFixed(2);
        }else{
            Keisan = Keisan_Fix + ((xValue - Keisan_Fix) * 0.6);
            Keisan = csRoundNumber(Keisan*100,1,0)/100;
            Keisan = Keisan.toFixed(2);
        }
        if (String(Keisan).indexOf(".") == -1) {
            Keisan = Keisan + ".00"
        }
        Keisan = cfNumericToCommaString(Keisan_Fix, 0) + ':' + String(Keisan).split(".")[1];

           return Keisan;
        }
}

//=======================================================================
//  機能概要      : 60進数⇒10進数変換
//=======================================================================
function afCngDecimalData(xValue)
{
    var Keisan_Fix = xValue.substring(0, xValue.indexOf(":"));
    var Keisan = xValue.substring(xValue.indexOf(":")+1);

    if (xValue==0){
        return " ";}
    else{
        // 小数部分
        if (Number(Keisan) != 0) {
            Keisan = csRoundNumber((Keisan/60)*100,1,0);
            Keisan = Keisan/100
        }
        return parseInt(Keisan_Fix) + parseFloat(Keisan);
    }
}

//=======================================================================
//  機能概要      : 背景色をｾｯﾄ
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function asSetBGColor(vIdx)
{

var xIdx;
xIdx = parseInt(vIdx);

        //ｴﾗｰﾃﾞｰﾀ
	    if($("#hidError" + xIdx).val()==1){
	        if ($("#tr_"+ xIdx +" td").hasClass("cell_error")==false){
			$("#tr_"+ xIdx +" td").removeClass("cell_field");
			$("#tr_"+ xIdx +" td").removeClass("cell_dakokusai");
			$("#tr_"+ xIdx +" td").removeClass("cell_ouen");
			$("#tr_"+ xIdx +" td").addClass("cell_error");}
	    //打刻差異有
		}else if($("#hidDakokusai" + xIdx).val()==1){
			if ($("#tr_"+ xIdx +" td").hasClass("cell_dakokusai")==false){
			$("#tr_"+ xIdx +" td").removeClass("cell_error");
			$("#tr_"+ xIdx +" td").addClass("cell_dakokusai");}
		//応援者
		}else if($("#hidOuensya" + xIdx).val()==1){
			if ($("#tr_"+ xIdx +" td").hasClass("cell_ouen")==false){
			$("#tr_"+ xIdx +" td").removeClass("cell_error");
			$("#tr_"+ xIdx +" td").addClass("cell_ouen");}
		//通常
		}else{
			if ($("#tr_"+ xIdx +" td").hasClass("cell_field")==false){
			$("#tr_"+ xIdx +" td").removeClass("cell_error");
			$("#tr_"+ xIdx +" td").addClass("cell_field");}
		}

}

//=======================================================================
//  機能概要      : 単価時間帯毎の時間計算
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function afSetTankaTimes(xIdx){
	var xLoop_Idx;
	var xLoop_Idx2;
	var xTime_Fr;
	var xTime_To;
	var xTime_Sta;
	var xTime_End;
	var xSyoriCnt;
	var xTime_MaxCnt;
	xTimeKei = new Array(4);
	xTimeRestKei = new Array(4);
	
	//２次元配列定義
	xTimes = new Array(4);
	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){
		xTimeKei[xLoop_Idx] = 0;
		xTimeRestKei[xLoop_Idx] = 0;
		xTimes[xLoop_Idx] = new Array(4);
		for (xLoop_Idx2=1;xLoop_Idx2<=4;xLoop_Idx2++){
			xTimes[xLoop_Idx][xLoop_Idx2] = 0;
		}
	}
	//画面項目格納用変数
	var xSyukkin;			
	var xTaikin;
	xRestS = new Array(3);
	xRestE = new Array(3);
	xTankaTime = new Array(4);
	xTankaTimeIdx = new Array(4);

	//出勤時間・退勤時間・休憩時間１～３・単価時間１～４・単価時間ｲﾝﾃﾞｯｸｽ１～４取得
	xSyukkin = $("#txtSyukkin" + xIdx).val(); 
	xTaikin = $("#txtTaikin" + xIdx).val();
	xRestS[1] = $("#txtRest1S_" + xIdx).val(); 
	xRestE[1] = $("#txtRest1E_" + xIdx).val(); 
	xRestS[2] = $("#txtRest2S_" + xIdx).val(); 
	xRestE[2] = $("#txtRest2E_" + xIdx).val(); 
	xRestS[3] = $("#txtRest3S_" + xIdx).val();  
	xRestE[3] = $("#txtRest3E_" + xIdx).val();    
	xTankaTime[1] = $("#hidTime1" + xIdx).val();  
	xTankaTime[2] = $("#hidTime2" + xIdx).val();  
	xTankaTime[3] = $("#hidTime3" + xIdx).val();  
	xTankaTime[4] = $("#hidTime4" + xIdx).val(); 
	xTankaTimeIdx[1] = $("#hidTimeIdx1" + xIdx).val();  
	xTankaTimeIdx[2] = $("#hidTimeIdx2" + xIdx).val();
	xTankaTimeIdx[3] = $("#hidTimeIdx3" + xIdx).val();
	xTankaTimeIdx[4] = $("#hidTimeIdx4" + xIdx).val();
	
	//単価設定数の取得
	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){
		if (xTankaTime[xLoop_Idx]!=""){
			xTime_MaxCnt = xLoop_Idx;
		}
	}

	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){	
	
		switch (xLoop_Idx){
		case 1:
			//出勤時間・退勤時間の単価時間を求める
			xTime_Fr = xSyukkin;
			xTime_To = xTaikin;
			break;
		default:
			//休憩時間１～３の単価時間を求める
			xTime_Fr = xRestS[xLoop_Idx - 1];
			xTime_To = xRestE[xLoop_Idx - 1];
			break;
		}

		//---------------------単価時間判定処理--------------------------//
		//正しい時間範囲が入力されている時
		if (xTime_Fr != "" && xTime_To != ""){
			
			//単価時間１のみを設定している場合
			if (xTankaTime[2] ==""){
				
				//時間数を加算
				xTimes[xLoop_Idx][xTankaTimeIdx[1]] += afGetTimes(xTime_Fr,xTime_To);
			}
			else {
				
				xSyoriCnt = 0;
				xTime_Sta = xTime_Fr;		//開始時間検索結果
				xTime_End = "";				//終了時間検索結果
				
				//終了時間検索結果が終了時間と一致するまでLoop
				while (xTime_End != xTime_To){


					xSyoriCnt += 1;			//処理ｶｳﾝﾄUp
					
					//検索開始時間セット
					if (xTime_End != ""){
						xTime_Sta = xTime_End;
					}
					
					//単価時間１と比較
					if (xTime_Sta < xTankaTime[1]){
						
						if (xTime_Sta <= xTime_To && (xTime_To < xTankaTime[1])){
							//～終了時間をセット
							xTime_End = xTime_To;
						}
						else {
							//～単価時間１をセット
							xTime_End = xTankaTime[1];
						}
						//単価時間Max時間数を加算
						xTimes[xLoop_Idx][xTankaTimeIdx[xTime_MaxCnt]] += afGetTimes(xTime_Sta,xTime_End);
					}
					
					else {
					
						//単価時間１・２と比較
						if (xTankaTime[1] <= xTime_Sta && xTime_Sta < xTankaTime[2]){ 

							if (xTime_Sta <= xTime_To && xTankaTime[1] <= xTime_To && xTime_To < xTankaTime[2]){ 
								//～終了時間をセット
								xTime_End = xTime_To;
							}
							else {
								//～単価時間２をセット
								xTime_End = xTankaTime[2];
							}
							//時間数を加算
							xTimes[xLoop_Idx][xTankaTimeIdx[1]] += afGetTimes(xTime_Sta,xTime_End);
						}

						else {
							
							//単価時間２・３と比較
							if ((xTankaTime[2] <= xTime_Sta && xTime_Sta < xTankaTime[3]) || 
									(xTankaTime[3] == "")){ 

								if ((xTime_Sta <= xTime_To && xTankaTime[2] <= xTime_To && xTime_To < xTankaTime[3]) ||
										(xTankaTime[3] == "" && (xTime_Sta <= xTime_To || (xTime_Sta > xTime_To && xTime_To < xTankaTime[1])))){ 
									//～終了時間をセット
									xTime_End = xTime_To;
								}
								else {
									if (xTankaTime[3] != ""){
										//～単価時間３をセット
										xTime_End = xTankaTime[3];
									}
									else {
										//～単価時間１をセット
										xTime_End = xTankaTime[1];
									}
								}
								//時間数を加算
								xTimes[xLoop_Idx][xTankaTimeIdx[2]] += afGetTimes(xTime_Sta,xTime_End);
							}
							
							else {
							
								//単価時間３・４と比較
								if ((xTankaTime[3] <= xTime_Sta && xTime_Sta < xTankaTime[4]) || 
										(xTankaTime[4] == "")){ 

									if ((xTime_Sta <= xTime_To && xTankaTime[3] <= xTime_To && xTime_To < xTankaTime[4]) ||
											(xTankaTime[4] == "" && (xTime_Sta <= xTime_To || (xTime_Sta > xTime_To && xTime_To < xTankaTime[1])))){ 
										//～終了時間をセット
										xTime_End = xTime_To;
									}
									else {
										if (xTankaTime[4] != ""){
											//～単価時間４をセット
											xTime_End = xTankaTime[4];
										}
										else {
											//～単価時間１をセット
											xTime_End = xTankaTime[1];
										}
									}
									//時間数を加算
									xTimes[xLoop_Idx][xTankaTimeIdx[3]] += afGetTimes(xTime_Sta,xTime_End);
								}
								
								else {
									
									//単価時間１と比較
									if (xTime_To < xTankaTime[1] || xTime_Sta <= xTime_To){
										//～終了時間をセット
										xTime_End = xTime_To;
									}
									else {
										//～単価時間１をセット
										xTime_End = xTankaTime[1];
									}
									//単価時間Max時間数を加算
									xTimes[xLoop_Idx][xTankaTimeIdx[xTime_MaxCnt]] += afGetTimes(xTime_Sta,xTime_End);
								}
							}
						}
					
						if (xSyoriCnt >=10){
							alert("単価時間設定でエラーが発生しました");
							return false;}
							
					}	
				}
			
			}
		}

	}
	//---------------------------------------------------------------//

	//勤務時間を集計
	for (xLoop_Idx=1;xLoop_Idx<=4;xLoop_Idx++){
		for (xLoop_Idx2=1;xLoop_Idx2<=4;xLoop_Idx2++){
			if (xLoop_Idx == 1){
				//出勤～退勤時間を加算
				xTimeKei[xLoop_Idx2] += xTimes[xLoop_Idx][xLoop_Idx2];
			}
			else {
				//休憩時間を加算
				xTimeRestKei[xLoop_Idx2] += xTimes[xLoop_Idx][xLoop_Idx2];
				//休憩時間１・２・３を減算
				xTimeKei[xLoop_Idx2] -= xTimes[xLoop_Idx][xLoop_Idx2];
			}
		}
	}
		
	//単価時間帯毎の時間を画面にセット
	//単価時間 小数第4位
	$("#hidTanFull1" + xIdx).val(xTimeKei[1]);
	$("#hidTanFull2" + xIdx).val(xTimeKei[2]);
	$("#hidTanFull3" + xIdx).val(xTimeKei[3]);
	$("#hidTanFull4" + xIdx).val(xTimeKei[4]);
	//単価時間 小数第2位
//	$("#hidTan1" + xIdx).val(Math.floor(xTimeKei[1] * 100) / 100);
//	$("#hidTan2" + xIdx).val(Math.floor(xTimeKei[2] * 100) / 100);
//	$("#hidTan3" + xIdx).val(Math.floor(xTimeKei[3] * 100) / 100);
//	$("#hidTan4" + xIdx).val(Math.floor(xTimeKei[4] * 100) / 100);
	//         四捨五入に変更
	$("#hidTan1" + xIdx).val(Math.round(xTimeKei[1] * 100) / 100);
	$("#hidTan2" + xIdx).val(Math.round(xTimeKei[2] * 100) / 100);
	$("#hidTan3" + xIdx).val(Math.round(xTimeKei[3] * 100) / 100);
	$("#hidTan4" + xIdx).val(Math.round(xTimeKei[4] * 100) / 100);
	//休憩時間 小数第4位
	$("#hidRestFull1" + xIdx).val(xTimeRestKei[1]);
	$("#hidRestFull2" + xIdx).val(xTimeRestKei[2]);
	$("#hidRestFull3" + xIdx).val(xTimeRestKei[3]);
	//休憩時間 小数第2位
//	$("#hidRest1" + xIdx).val(Math.floor(xTimeRestKei[1] * 100) / 100);
//	$("#hidRest2" + xIdx).val(Math.floor(xTimeRestKei[2] * 100) / 100);
//	$("#hidRest3" + xIdx).val(Math.floor(xTimeRestKei[3] * 100) / 100);
	//         四捨五入に変更
	$("#hidRest1" + xIdx).val(Math.round(xTimeRestKei[1] * 100) / 100);
	$("#hidRest2" + xIdx).val(Math.round(xTimeRestKei[2] * 100) / 100);
	$("#hidRest3" + xIdx).val(Math.round(xTimeRestKei[3] * 100) / 100);
	//実働時間を画面にセット 小数第2位(小数第3位を切捨)
//	$("#hidWork" + xIdx).val(Math.floor((xTimeKei[1]+xTimeKei[2]+xTimeKei[3]+xTimeKei[4]) * 100) / 100);
	//         四捨五入に変更
	$("#hidWork" + xIdx).val(Math.round((xTimeKei[1]+xTimeKei[2]+xTimeKei[3]+xTimeKei[4]) * 100) / 100);
	
	return true;
	
}

//=======================================================================
//  機能概要      : 時間計算
//  引数          : 
//=======================================================================
function afGetTimes(xTime_Fr,xTime_To){	
	var xTimes
	var xTimes_4
	var xDate
	
	//system日付取得
	Date_Fr = new Date();
	Date_To = new Date();

	//時間範囲をセット
	Date_Fr.setHours(Number(xTime_Fr.substr(0,2)),Number(xTime_Fr.substr(3,2)),0,0);
	Date_To.setHours(Number(xTime_To.substr(0,2)),Number(xTime_To.substr(3,2)),0,0);
		
	//日跨ぎの場合
	if (Date_Fr > Date_To){
		//前日をｾｯﾄ
		xDate = Date_Fr.getDate();
		xDate -= 1;
		Date_Fr.setDate(xDate);
	}
	
	//時間差取得
	xTimes = (Date_To - Date_Fr) / (60*60*1000);
	
	//小数第5位を四捨五入
	xTimes_4 = Math.round(xTimes * 10000) / 10000;
	
	return xTimes_4;
	
}

//=======================================================================
//  機能概要      : 時間の重複ﾁｪｯｸ
//  引数          : 引数例）出勤時間、退勤時間、休憩開始時間、休憩終了時間
//=======================================================================
function afInTime(xOutTime_Fr,xOutTime_To,xInTime_Fr,xInTime_To){	
	var HH;
	HH = 0;
	
	//出勤時間 > 退勤時間
	if (xOutTime_Fr > xOutTime_To){
		
		//退勤時間に24時間加算
		HH = Number(xOutTime_To.substr(0,2)) + 24;
		xOutTime_To = String(HH) + xOutTime_To.substr(2,3);
		
		//休憩開始時間 > 休憩終了時間
		if (xInTime_Fr > xInTime_To){
		
			//休憩終了時間に24時間加算
			HH = Number(xInTime_To.substr(0,2)) + 24;
			xInTime_To = String(HH) + xInTime_To.substr(2,3);
					
		}
		else {
		
			//休憩終了時間 < 出勤時間
			if (xInTime_To < xOutTime_Fr){
				
				//休憩開始時間24時間加算
				HH = Number(xInTime_Fr.substr(0,2)) + 24;
				xInTime_Fr = String(HH) + xInTime_Fr.substr(2,3);
				
				//休憩終了時間に24時間加算
				HH = Number(xInTime_To.substr(0,2)) + 24;
				xInTime_To = String(HH) + xInTime_To.substr(2,3);
			}
			
		}
	}
	
	//出勤時間<=休憩開始時間<=休憩終了時間<=退勤時間
	if ((xInTime_Fr <= xInTime_To) && (xOutTime_Fr <= xInTime_Fr) && (xInTime_To <= xOutTime_To)){
		return true;
	}			
	else {
		return false;
	}
	
}

//=======================================================================
//  機能概要      : 休憩時間の重複ﾁｪｯｸ
//  引数          : 引数例）休憩開始時間①、休憩終了時間①、休憩開始時間②、休憩終了時間②
//=======================================================================
function afInTime2(vStartTime_Fr,vEndTime_To,vOutTime_Fr,vOutTime_To,vInTime_Fr,vInTime_To){	
	var HH;
	HH = 0;	
	var xOutTime_Fr;
	var xOutTime_To;
	var xInTime_Fr;
	var xInTime_To;

	xOutTime_Fr = vOutTime_Fr;
	xOutTime_To = vOutTime_To;
	xInTime_Fr = vInTime_Fr;
	xInTime_To = vInTime_To;
	//休憩時間1と2のチェック
	if( (vStartTime_Fr > vEndTime_To) && (vOutTime_Fr > vOutTime_To)) {
	    //休憩終了時間①に24時間加算
		HH = Number(vOutTime_To.substr(0,2)) + 24;
		xOutTime_To = String(HH) + vOutTime_To.substr(2,3);
		if (vStartTime_Fr > vInTime_Fr) {
		    //休憩開始時間②、休憩終了時間②に24時間加算
		    HH = Number(vInTime_Fr.substr(0,2)) + 24;
		    xInTime_Fr = String(HH) + vInTime_Fr.substr(2,3);
		    HH = Number(vInTime_To.substr(0,2)) + 24;
		    xInTime_To = String(HH) + vInTime_To.substr(2,3);
		}
	}
	if ((vStartTime_Fr > vEndTime_To) && (vOutTime_To > vInTime_Fr)) {
	    //休憩開始時間②、休憩終了時間②に24時間加算
		HH = Number(vInTime_Fr.substr(0,2)) + 24;
		xInTime_Fr = String(HH) + vInTime_Fr.substr(2,3);
		HH = Number(xInTime_To.substr(0,2)) + 24;
		xInTime_To = String(HH) + vInTime_To.substr(2,3);
		if (vStartTime_Fr >= vOutTime_Fr || vEndTime_To < vInTime_Fr ) {
		    //休憩開始時間①、休憩終了時間①に24時間加算
		    HH = Number(vOutTime_Fr.substr(0,2)) + 24;
		    xOutTime_Fr = String(HH) + vOutTime_Fr.substr(2,3);
		    HH = Number(vOutTime_To.substr(0,2)) + 24;
		    xOutTime_To = String(HH) + vOutTime_To.substr(2,3);
		}
	}			
	if ((vStartTime_Fr > vEndTime_To) && (vInTime_Fr > vInTime_To)) {
	    //休憩終了時間②に24時間加算
		HH = Number(vInTime_To.substr(0,2)) + 24;
		xInTime_To = String(HH) + vInTime_To.substr(2,3);
		if (vStartTime_Fr >= vOutTime_Fr) {
		    //休憩開始時間①、休憩終了時間①に24時間加算
		    HH = Number(vOutTime_Fr.substr(0,2)) + 24;
		    xOutTime_Fr = String(HH) + vOutTime_Fr.substr(2,3);
		    HH = Number(vOutTime_To.substr(0,2)) + 24;
		    xOutTime_To = String(HH) + vOutTime_To.substr(2,3);
		}
	}			
		
	//休憩開始①<=休憩終了①<=休憩開始②<=休憩終了②	
	if ((xOutTime_Fr <= xOutTime_To) && (xOutTime_To <= xInTime_Fr) && (xInTime_Fr <= xInTime_To)){
		return true;
	}			
	else {
		return false;
	}
	
}

//=======================================================================
//  機能概要      : 入力ﾁｪｯｸ
//  引数          : jKbn：0[更新] 1[強制更新]
//=======================================================================
function afCheck(jKbn)
{
var xIdx;
var xIdx2;
var xIdx3;
var xFlg;
var xSyu;
var xTai;
var xKir;
var mFlg;
var vSuStr;
var vUpdFlg;

	afSaikeisan(frmUpdate.hidLine.value);
	xFlg=false;
	mFlg=false;
	vUpdFlg=false;
	
	for (xIdx=0;xIdx<frmUpdate.hidDataCnt.value;xIdx++){
	    
		xKir = $("#hidKirikaeTime" + xIdx).val();
		if ($("#hidControl" + xIdx).val()==0){
	    
			//勤務区分の種別(出勤 OR 退勤)を取得
			vSuStr = $("#idKinmuKbn" + xIdx).val();
			vSuStr = vSuStr.substring(2,1);
			//勤務区分が欠勤で出勤・退勤・休憩項目に入力がある場合
			if ((vSuStr==1 &&   
				 ($("#txtSyukkin" + xIdx).val()!=""  || $("#txtTaikin" + xIdx).val()!="" || 
				  $("#txtRest1S_" + xIdx).val()!=""  || $("#txtRest1E_" + xIdx).val()!="" || 
				  $("#txtRest2S_" + xIdx).val()!=""  || $("#txtRest2E_" + xIdx).val()!="" || 
				  $("#txtRest3S_" + xIdx).val()!=""  || $("#txtRest3E_" + xIdx).val()!=""))
				 ||(vSuStr==1 && ($("#txtCnt1_" + xIdx).val()!="" || $("#txtCnt2_" + xIdx).val()!="" || $("#txtCnt3_" + xIdx).val()!=""))){

				alert("正しい勤務区分を選択してください");
				$("#idKinmuKbn" + xIdx).focus();
				return false;
				}
			   //応援ﾃﾞｰﾀが存在する場合で、勤務区分の種別が欠勤であれば強制的に通常にｾｯﾄする
			   if (vSuStr==1 && $("#imgOuen_" + xIdx).html()=="有"){
					$("#idKinmuKbn" + xIdx).val("00");
					$("#hidSyubetu" + xIdx).val(0);
					$("#hidError" + xIdx).val(1);
					asSetBGColor(xIdx);
					vSuStr=0;
			   }
			   //勤務区分の種別が出勤で実労働時間が0
			   if (vSuStr==0 && $("#hidWork" + xIdx).val()==0){
					xFlg = true;
			   }else{
					if ($("#hidWork" + xIdx).val() >0){
					//日付切替時間を跨いだ勤怠データには、Warning表示
					xSyu = $("#txtSyukkin" + xIdx).val();
					xTai = $("#txtTaikin" + xIdx).val();

					if (((xSyu==xTai)||((xSyu>xTai)&&(xSyu<xKir||xTai>xKir))||(xSyu<xTai&&xSyu<xKir&&xTai>xKir))==true)
					{mFlg=true;}}
				}
						
		}
		//勤務区分の隠し項目ｾｯﾄ
		asSetKinmuKbn(xIdx);
	}
	
var xMsg;
	if (xFlg) {
		if (mFlg) {
			xMsg = "エラーデータ及び日付跨ぎのデータがありますが、更新してもよろしいですか？";
		} else {
			xMsg = "エラーデータがありますが、更新してもよろしいですか？";
		}
	} else {
		if (mFlg) {
			xMsg = "日付跨ぎのデータがありますが、更新してもよろしいですか？";
		} else {
			if (jKbn==1) {
				xMsg = "変更していないデータも更新されますがよろしいですか？\n※最新の単価で人件費計算します";
			} else {
				xMsg = "更新してもよろしいですか？";
			}
		}
	}
	if (jKbn==1) {
		if (xFlg || mFlg) {
			xMsg += "\n※変更していないデータも含め、最新の単価で人件費計算します";
		}
        /*
		if (",<% = P_CON_FORCE_ADJUST_KOTSUHI_DISABLE_KIGYO_LIST %>,".indexOf(frmUpdate.selKigyo.value) < 0) {
			xMsg += "\n※自店交通費は従業員マスタの交通費で上書きされます";
		}
        */
	}
	if (!confirm(xMsg)) {
		return false;
	}
	if (jKbn==1) {
		frmUpdate.hidPhase.value=3;
	} else {
		frmUpdate.hidPhase.value=2;
	}
	document.frmUpdate.action = "../tbf05<%=apintFcMode%>/default.asp";
	document.frmUpdate.submit();
}

//=======================================================================
//  機能概要      : ﾘﾝｸ押下時
//  引数          : xFlg：0[氏名押下] 1[年月日押下]
//                : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
function asLinkClick(xFlg,xIdx){

	if (xFlg==0){
	//氏名押下時、従業員検索を実行する
		
		//検索条件をｾｯﾄ 
		frmUpdate.hidrdoKensaku.value="1";
		$("#hidLinkYMD").val($("#hidYMD" + xIdx).val());
		$("#selTenpo").val("0");
		$("#selBusho").val("0");
		$("#hidSyainCd").val($("#hidSyainCd" + xIdx).val());
		//月度を取得する為、勤怠基本ﾏｽﾀの取得企業と社員区分をｾｯﾄ
		if ($("#hidFcFlg" + xIdx).val()=="0"){
			$("#hidLinkKigyoCD").val($("#selKigyo").val());
		}else{
			$("#hidLinkKigyoCD").val($("#hidFcKigyoCD" + xIdx).val());
		}
		$("#hidLinkSyainKbn").val($("#hidSyainKbn" + xIdx).val());
	}else{
	
	//日付押下時、年月日検索を実行する
		//検索条件をｾｯﾄ 
		frmUpdate.hidrdoKensaku.value="0";
		frmUpdate.hidrdoKintai.value="0";
		frmUpdate.hidrdoOuen.value="2";
		$("#hidLinkYMD").val($("#hidYMD" + xIdx).val());
		$("#hidTenpo").val($("#hidShainTenpo" + xIdx).val());
		$("#selBusho").val(0);
		$("#hidSyainCd").val();
	}
	
	//処理ﾌｪｰｽﾞｾｯﾄ
	frmUpdate.hidPhase.value="1";
	frmUpdate.hidLink.value="1";
	
	//画面遷移
	document.frmUpdate.action = "../tbf05<%=apintFcMode%>/default.asp";
	document.frmUpdate.submit();
}

//=======================================================================
//  機能概要      : 詳細ﾎﾞﾀﾝ押下時
//  引数          : xIdx：対象行ｲﾝﾃﾞｯｸｽ
//=======================================================================
var openedIndex = ""
function asDisabledSwitch(vIdx)
{
	// 既に開いているｻﾌﾞﾍｯﾀﾞｰを閉じる
	openedIndex=""+openedIndex;
    if ((openedIndex != "") && (openedIndex != vIdx)) {
         asDisabledSwitch(openedIndex);
    }
    if ($("#divSubTitle1_" + vIdx).css("display") == "none") {
	//明細行表示
		$("#fontYajirushi_" + vIdx).removeClass("rotation90");
		$("#fontYajirushi_" + vIdx).addClass("rotation0");
        $("#divSubTitle1_" + vIdx).css("display","");
		openedIndex = vIdx;
		$('#divMeisaiTblNull').hide();
    }else{
 	//明細行非表示
		$("#fontYajirushi_" + vIdx).removeClass("rotation0");
		$("#fontYajirushi_" + vIdx).addClass("rotation90");
		$("#divSubTitle1_" + vIdx).css("display","none");
		openedIndex = "";
		$('#divMeisaiTblNull').show();
    }

}

//-->
</script>
<%
End Sub
%>

<%
Sub csCommonAjaxWaitHtml2()
'************************************************************************
'*  関数名　　    : Sub csCommonAjaxWaitHtml2() 
'*  機能概要　    : 更新時待機中の画像を書き出すHTML文を作成
'*  引数　　　    : 無し
'*  備考　　　    :
'*  更新履歴　　  : Rev 12.1.26 新規作成 by 西野
'************************************************************************
%>
<div id="divUpdateWait" style="position:absolute; display:none; z-index:20;">
	<table>
	<tr><td>
		<table class="tbl_radius tbl_border" align="center">
		<tr>
			<td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
			</td>
		</tr>
		</table>
	</td></tr>
	</table>
</div>
<%
End Sub
%>
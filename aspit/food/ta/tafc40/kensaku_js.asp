<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
%>
<script Language="JavaScript">
<!--

//検索画面非表示ﾎﾞﾀﾝｸﾘｯｸ時処理
function asClickSearchLayerButton(){
	if (document.getElementById("divKensaku").style.display == 'none'){
		//表示させる
		asChangeKensakuDisplay("on");
	}else{
		//非表示にする
		asChangeKensakuDisplay("off");
	}
}

//検索画面非表示処理
function asChangeKensakuDisplay(vValue){

	if (vValue == 'on'){
		//表示させる
		$("#divKensaku").show();
		//画像はCLOSEの画像に
		document.getElementById("imgSearchLayer").src = '<%cwStr(G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA)%>';
		document.getElementById("imgSearchLayer").alt = '出力条件を非表示にします';
	}else{
		//非表示にする
		$("#divKensaku").hide();
		//画像はOPENの画像に
		document.getElementById("imgSearchLayer").src = '<%cwStr(G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA)%>';
		document.getElementById("imgSearchLayer").alt = '出力条件を表示します';
	}
}

//検索ﾘｾｯﾄﾎﾞﾀﾝ押下
function afClickReset(){

    //対象日のﾘｾｯﾄ
    document.frmKensaku.Taisyo_Year.value  = document.frmKensaku.hidResetYear.value;
    document.frmKensaku.Taisyo_Month.value = document.frmKensaku.hidResetMonth.value;
    document.frmKensaku.Taisyo_Day.value   = document.frmKensaku.hidResetDay.value;

    <%If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
        //店舗のﾘｾｯﾄ
        //先頭行を指定
        document.frmKensaku.selTenpo.options[0].selected = true;
    <%End If%>
}

//曜日名表示
function afGetYoubi(){

	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
}

//検索項目入力ﾁｪｯｸ処理
function afKensakuCheck(){

	if (csjCheckYear()==false){return false;}

	//日付妥当性ﾁｪｯｸ
	<% csChkDate "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day"%>
    //日付範囲ﾁｪｯｸ（過去31日までOK）	
	if (String($("#idFromYear").val()) + String($("#idFromMonth").val()) + String($("#idFromDay").val()) < <%cwStr(apstrCheckDate)%>){
	    alert("過去31日分のみ入力可能です");
		document.frmKensaku.Taisyo_Year.focus();
		return false;
	}

	//選択店舗名称をｾｯﾄ
	<%If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
		document.frmKensaku.hidSelTenpoName.value = document.frmKensaku.selTenpo.options[document.frmKensaku.selTenpo.selectedIndex].text;
	<%Else%>
		document.frmKensaku.hidSelTenpoName.value = '<%cwStr(Session("wk_BrcName"))%>'
	<%End If%>

	return true;
}

//検索ﾎﾞﾀﾝ押下処理
function asKensakuClick(){

	//入力ﾁｪｯｸ
	if (afKensakuCheck()==true){
		//hidden項目の設定
		document.frmKensaku.hidShoriMode.value = 1;
		
		//画面遷移用hidden項目の設定
		document.frmKensaku.hidKensakuOn.value = 1;
		
		//submit処理
		document.frmKensaku.submit();

		//検索ﾎﾞﾀﾝ非表示
		$("#imgKensaku").toggle(false);
		$("#imgUpdate").toggle(false);
	}
}

//更新ﾎﾞﾀﾝ押下処理
function asKoushinClick(){

    //更新用hidden項目をｾｯﾄ
    asSetHiddenBeforeUpdate();

	//入力ﾁｪｯｸ
    if (afTourokuChk()==true){
        var xstrMessage = "";  //確認メッセージ用文字列
        //ﾏｲﾅｽ値存在ﾁｪｯｸ
        if (afMinusNotExists()==false){
            xstrMessage = "マイナス値が存在しますが";
        }
        //日報事前入力データ登録区分によりメッセージを分岐	        
        if(<%cwStr(aplngInputDataTourokuKubun)%> == <%cwStr(P_CON_INPUT_DATA_TOUROKU_KUBUN_GASSAN)%>){
            xstrMessage = xstrMessage + "連携データに合算する値を";
        }else{
            xstrMessage = xstrMessage + "連携データに上書きする値を";
        }
        //既にデータが存在するか否かでメッセージを分岐
        if (<%cwStr( apintDataExistFlg)%> == 0){
            //「～登録してよろしいですか？」
            xstrMessage = xstrMessage + MSG_COMF002;
        }else{
            //「～更新してよろしいですか？」
            xstrMessage = xstrMessage + MSG_COMF003;
        }
        if (confirm(xstrMessage)==false){
            //全ての項目をｶﾝﾏ編集に再ｾｯﾄ
            asAllCanmaFormat();
            return false;
        }
	
		//hidden項目の設定
		document.frmMeisai.hidShoriMode.value = 2;

		//submit処理
		document.frmMeisai.submit();
		
		//検索ﾎﾞﾀﾝ非表示
		$("#imgKensaku").toggle(false);
		//更新ﾎﾞﾀﾝ非表示
		$("#imgUpdate").toggle(false);
	}else{
		//全ての項目をｶﾝﾏ編集に再ｾｯﾄ
		asAllCanmaFormat();
	}
}

//売上日報入力(taf110）へのリンク押下処理
function asOnClickLink(vstrSeniGamenURL) {

    //Cookie設定処理
	var kensakudata = new Array();
	var backflg     = document.frmKensaku.hidBackflg.value;
	var count       = document.frmKensaku.hidCookieCount.value;
	kensakudata["nextSearchExecuteFlg"] = document.frmKensaku.nextSearchExecuteFlg.value;
	kensakudata["MeisaiselTenpo"]       = document.frmMeisai.hidSelTenpoCd.value;
	kensakudata["selFromYear"]          = document.frmMeisai.Taisyo_Year.value;
	kensakudata["selFromMonth"]         = document.frmMeisai.Taisyo_Month.value;
	kensakudata["selFromDay"]           = document.frmMeisai.Taisyo_Day.value;
	csSetCookieDdown(kensakudata,backflg,count);

	document.frmKensaku.action = vstrSeniGamenURL;
	document.frmKensaku.submit();
}

//-->
</script>
<%
End Sub
%>
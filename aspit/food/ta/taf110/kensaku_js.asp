<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.11 新規作成 by 神田
'*                : Rev 15.10.30 マイナス入力許可対応  by 土井
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.7.11 新規作成 by 神田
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
		document.getElementById("imgSearchLayer").src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>';
		document.getElementById("imgSearchLayer").alt = '出力条件を非表示にします';
	}else{
		//非表示にする
		$("#divKensaku").hide();
		//画像はOPENの画像に
		document.getElementById("imgSearchLayer").src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>';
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
	if (document.frmKensaku.hidResetTenpoIdx.value == 0){
		//先頭行を指定
		document.frmKensaku.selTenpo.options[0].selected = true;
	}else{
		//選択した店舗を指定
		document.frmKensaku.selTenpo.value = document.frmKensaku.hidResetTenpoIdx.value;
	}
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
	//未来日付は入力不可ﾁｪｯｸ
	var jYear    = document.frmKensaku.Taisyo_Year.value;
	var jMonth   = document.frmKensaku.Taisyo_Month.value;
	var jDate    = document.frmKensaku.Taisyo_Day.value;
	jMonth = eval(jMonth) - 1;
	var jSysDate = new Date();
	var jUriage  = new Date(jYear , jMonth , jDate);	
	if (jSysDate < jUriage){
		alert(MSG_ERR009);
		document.frmKensaku.Taisyo_Year.focus();
		return false;
	}

	//選択店舗名称をｾｯﾄ
	<%If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
		document.frmKensaku.hidSelTenpoName.value = document.frmKensaku.selTenpo.options[document.frmKensaku.selTenpo.selectedIndex].text;
	<%Else%>
		document.frmKensaku.hidSelTenpoName.value = '<%= Session("wk_BrcName") %>'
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

	//入力ﾁｪｯｸ
	if (afTourokuChk()==true){
	    //ﾏｲﾅｽ値存在ﾁｪｯｸ
	    if (afMinusNotExists()==true){
	        //登録ﾒｯｾｰｼﾞ
	        if (<%= apintDataExistFlg %> == 0){
	            //登録してよろしいですか？
	            if (confirm(MSG_COMF002)==false){return false;}
	        }else{
	            //「更新してよろしいですか？」
	            if (confirm(MSG_COMF003)==false){return false;}
	        }
	    }else{
	        //登録ﾒｯｾｰｼﾞ
	        if (<%= apintDataExistFlg %> == 0){
	            //登録してよろしいですか？
	            if (confirm("マイナス値が存在しますが登録してよろしいですか？")==false){return false;}
	        }else{
	            //「更新してよろしいですか？」
	            if (confirm("マイナス値が存在しますが更新してよろしいですか？")==false){return false;}
	        }
	    }
	
		//hidden項目の設定
		document.frmMeisai.hidShoriMode.value = 2;

		//画面遷移用hidden項目の設定
		document.frmMeisai.hidKensakuOn.value = 1;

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

//-->
</script>
<%
End Sub
%>
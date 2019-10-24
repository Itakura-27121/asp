<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************

Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 13.3.25 新規作成 by 田坂
'************************************************************************
%>
<script type="text/javascript">
<!--

//検索画面非表示ボタンクリック時処理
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

//検索リセットボタン押下
function afClickReset(){

	//対象日のリセット
	document.frmKensaku.Taisyo_Year.value  = document.frmKensaku.hidResetYear.value;
	document.frmKensaku.Taisyo_Month.value = document.frmKensaku.hidResetMonth.value;
	document.frmKensaku.Taisyo_Day.value   = document.frmKensaku.hidResetDay.value;

<%If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
	//店舗のリセット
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

//検索項目入力チェック処理
function afKensakuCheck(){

	if (csjCheckYear()==false){return false;}

	//日付妥当性チェック
	<% csChkDate "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day"%>
	//未来日付は入力不可チェック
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

	//選択店舗名称をセット
	<%If Cstr(Session("wk_ComType")) = Cstr(CON_HONBU) Then%>
		document.frmKensaku.hidSelTenpoName.value = document.frmKensaku.selTenpo.options[document.frmKensaku.selTenpo.selectedIndex].text;
	<%Else%>
		document.frmKensaku.hidSelTenpoName.value = '<%= Session("wk_BrcName") %>'
	<%End If%>

	return true;
}

//検索ボタン押下処理
function asKensakuClick(){

	//入力チェック
	if (afKensakuCheck()==true){
		//hidden項目の設定
		document.frmKensaku.hidShoriMode.value = 1;
		
		//submit処理
		document.frmKensaku.submit();

		//検索ボタン非表示
		$("#imgKensaku").toggle(false);
		$("#imgUpdate").toggle(false);
	}
}

//更新ボタン押下処理
function asKoushinClick(){
    var jMessage

	//入力チェック
	if (afTourokuChk()==true){

		//登録メッセージ
		if ("<%= apblnDataExistFlg %>" == "False"){
			//登録してよろしいですか？
            jMessage = MSG_COMF002;
		}else{
			//「更新してよろしいですか？」
            jMessage = MSG_COMF003;
		}
    	if (confirm(jMessage)==false){
		    //全ての項目をカンマ編集に再セット
		    asAllCanmaFormat();
            return false;
        }
	
		//hidden項目の設定
		document.frmMeisai.hidShoriMode.value = 2;

		//submit処理
		document.frmMeisai.submit();
		
		//検索ボタン非表示
		$("#imgKensaku").toggle(false);
		//更新ボタン非表示
		$("#imgUpdate").toggle(false);
	}else{
		//全ての項目をカンマ編集に再セット
		asAllCanmaFormat();
	}
}

//-->
</script>
<%
End Sub
%>
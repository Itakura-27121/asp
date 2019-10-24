<!-- js_common.asp Rev 15.8.31 -->

<%
'************************************************************************
'*  ファイル名　  : js_common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　　　: Rev 11.12.22 新勤怠管理対応 by 高木
'*                : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
%>

<%
Sub asCreateJavascript_kensaku()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_kensaku() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/05/09 Ver 001 版数を001とする by 神田
'*			　: Rev 11.12.22 新勤怠管理対応 by 高木
'*            : Rev 15.8.31  №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function(){

	/*
	 初期ロード時
	*/
	if (<%= apintErrCd %> == 0){
		asSetDate();
		if (<%= CLng(Right(Session("PROCID"),1)) %> == 0){
			afSetList();
		}
		//--- 管理者ﾛｸﾞｲﾝのみ締解除処理可能
		if (<%= Trim(CStr(Session("ComType"))) %> != "1"){
			asSetSearchKaizyoDis(0);
		}
	}else{

		asSetSearchDis(0);
		asSetShimeBtnDis(0);
		asSetSearchKaizyoDis(0);
		asSetShimeKaizyoBtnDis(0);
		$("#idSearchLayer").hide();
	}


})

/****************************
  ﾎﾞﾀﾝ表示・非表示処理
    vFlg → 0:非表示 / 1:表示
*****************************/
//検索実行ﾎﾞﾀﾝ
function asSetSearchDis(vFlg){
	if (vFlg == 0){
		document.getElementById('imgSearch').style.display = 'none';
	}else{
		document.getElementById('imgSearch').style.display = 'inline';
	}
}

//締実行ﾎﾞﾀﾝ
function asSetShimeBtnDis(vFlg){
	if (vFlg == 0){
		document.getElementById('imgShimeBtn').style.display = 'none';
	}else{
		document.getElementById('imgShimeBtn').style.display = 'inline';
	}
}

/*
 検索実行（解除）ﾎﾞﾀﾝ
*/
function asSetSearchKaizyoDis(vFlg){
	if (vFlg == 0){
		$("#imgSearchKaizyo").hide();
	}else{
		$("#imgSearchKaizyo").show();
	}
}

/*
 締解除ﾎﾞﾀﾝ
*/
function asSetShimeKaizyoBtnDis(vFlg){
	if (vFlg == 0){
		$("#imgShimeKaizyoBtn").hide();
	}else{
		$("#imgShimeKaizyoBtn").show();
	}
}

//検索部の表示･非表示ﾎﾞﾀﾝ
function asSetKensakuDisplay(vFlg){
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

/****************************
  画面の設定/制御処理
*****************************/
//年月を設定
function asSetDate()
{
	frmSearch.hidShimeM.value=frmSearch.selYear.value + "/" + frmSearch.selMonth.value
}

//ﾗｼﾞｵﾎﾞﾀﾝ設定処理
function afSetList()
{
	if(frmSearch.hidFcFlg.value==1){
		if (frmSearch.rdoShime[0].checked==true){
			//締単位=0(企業)のとき
			frmSearch.selTenpo.disabled=true;
			frmSearch.selTenpo.value="0";
		}else{
			//締単位=1(直営/FC)のとき
			frmSearch.selTenpo.disabled=false;
		}
	}
	return true;
}

//-->
</script>
<%
End Sub
%>
<!-- yoteiList_js.asp -->
<%
'************************************************************************
'*	ファイル名　: yoteiList_js.asp
'*  機能概要　　: 勤務予定者一覧のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_yoteiList()
'************************************************************************
'*  関数名　　: Sub asJavaScript_yoteiList()
'*  機能概要　: 勤務予定者一覧のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function(){

	//予定者を従業員ごとに表示・非表示処理
	asShowYoteiListRowInformation();

});


//予定者一覧テーブルの表示・非表示処理
function asSwitchYoteiListTableDisplay(){

	if ($('#divYoteiListTable').css('display')=='none'){
		//表示させる
		asSetYoteiListTableDisplay(true);
	}else{
		//非表示にする
		asSetYoteiListTableDisplay(false);
	}
	
	//スクロール再セット
	asTableScrollSet();
}

//予定者一覧テーブルの表示・非表示処理
function asSetYoteiListTableDisplay(vFlg){

	if (vFlg == true){
		$('#divYoteiListTable').show();
		//画像はCLOSEの画像に
		$('#imgYoteiListTableSwitchClose').hide();
		$('#imgYoteiListTableSwitchOpen').show();
	}else{
		$('#divYoteiListTable').hide();
		//画像はOPENの画像に
		$('#imgYoteiListTableSwitchOpen').hide();
		$('#imgYoteiListTableSwitchClose').show();
	}
}

//予定者を従業員ごとに表示・非表示処理
function asShowYoteiListRowInformation(){

	var today = new Date( $('#IDhidServerNowTime').val() );
	var hour  = today.getHours();
	var jRow;
	var jIdx;
	var jHour;
	var jDisplayFlg=false;

	//予定者ループ
	for (jRow=0; jRow<=$('#hidYoteiListCount').val(); jRow++){
		//値初期値
		jDisplayFlg=false;

		//今の時間から＋4時間で判別
		for (jIdx=0; jIdx < <%=P_CON_HOUR_YOTEI_DISPLAY%>; jIdx++){
			jHour = Number(hour) + jIdx;
			if (jHour >= 24){
				jHour = jHour - 24;
			}
			jHour = cfRight('0' + jHour, 2);
			if ($('#hidCellCheckFlg_' + jRow + '_' + jHour).val()=='1'){
				jDisplayFlg = true;
			}
		}

		//表示か非表示か
		if (jDisplayFlg == true){
			//表示
			$('#tdYoteiListRow_' + jRow).show();
		}else{
			//非表示
			$('#tdYoteiListRow_' + jRow).hide();
		}
	}

}

//-->
</script>
<%
End Sub
%>
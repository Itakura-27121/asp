<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 明細部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Meisai()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Meisai()
'*  機能概要　　: 明細画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//ボタン・チェックボックスの使用可
	asSetMeisaiImageCheckDisplay(true);

	//明細保持情報をセット
	$('#idhidSessionId').val('<%= apstrSessionId %>');
	$('#idhidSystemDate').val('<%= apstrSystemDate %>');

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓

	//------------------------------------------------
	// 全選択押下時処理
	//------------------------------------------------
	$("#btnSelectAll").click(function () {
		$('input[name=chkSelect]').attr('checked', true);
	});

	//------------------------------------------------
	// 全選択解除押下時処理
	//------------------------------------------------
	$("#btnSelectCancel").click(function () {
		$('input[name=chkSelect]').attr('checked', false);
	});

//各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑

})

//画像の表示非表示処理
//vDisplayFlag:true⇒ボタン・チェック使用可 / false⇒ボタン・チェック使用不可
function asSetMeisaiImageCheckDisplay(vDisplayFlag){

	if (vDisplayFlag){
	//使用可
		if ($('input[name=chkSelect]').length > 0){
			//チェックボックスが存在
			$('#btnSelectAll').show();
			$('#btnSelectCancel').show();
			$('#btnSelectAll').css('visibility', '');
			$('#btnSelectCancel').css('visibility', '');
			$('input[name=chkSelect]').attr('disabled', '');
			if ( $('#idhidKensakuShimeKbn').val()=='0' ){
				//締実行ボタン表示
				$('#imgShimeExe').show();
			}else{
				//締解除ボタン表示
				$('#imgShimeRelease').show();
			}
		}
		if ( $('#idhidKensakuShimeKbn').val()!='0' ){
			//締解除マーク表示
			$('#idShimeCancelMark').show();
		}
	}else{
	//使用不可
		if ($('input[name=chkSelect]').length > 0){
			//チェックボックスが存在
			$('#btnSelectAll').css('visibility', 'hidden');
			$('#btnSelectCancel').css('visibility', 'hidden');
			$('input[name=chkSelect]').attr('disabled', 'disabled');
			if ( $('#idhidKensakuShimeKbn').val()=='0' ){
				//締実行ボタン表示
				$('#imgShimeExe').hide();
			}else{
				//締解除ボタン表示
				$('#imgShimeRelease').hide();
			}
		}
	}
}



//処理状況をチェック
function asCheckExeRunning(){

	var jText = $('#divShimeExe').html();

	switch ( jText ){
		case '':
		//初期処理時
			//選択されている店舗の備考を"処理中"に
			var jHtml = '';
			jHtml += '<marquee>';
			if ($('#idhidKensakuShimeKbn').val()=='0'){
				//締処理
				jHtml += '<font class="forMessage">小口現金締処理中。しばらくお待ちください。</font>';
			}else{
				//締処理解除
				jHtml += '<font class="forMessage">小口現金締処理解除中。しばらくお待ちください。</font>';
			}
			jHtml += '</marquee>';
			$('input[name=chkSelect]:checked').each(function(i, elem){
				var jIdName = elem.id;
				var jIdx = jIdName.replace("idchkSelect_","");
				$('#idtdBikou_' + jIdx).html(jHtml);
			})
			//5秒後に再度読み込み
			setTimeout( function() {
				asLoadExecute('#divShimeExe', '<%= P_CON_PHASE_EXE_RUNNING %>');
			}, 5000);

			break;
		default:
			if (isNaN(jText)==true){
				//数値以外⇒何らかのVbScriptエラーでメッセージ作成されている
				$('#imgSearch').show();
				$('#divShimeExe').show();
				//ボタン・チェックボックスの使用可
				asSetMeisaiImageCheckDisplay(true);
				//処理中メッセージのリセット
				$('input[name=chkSelect]:checked').each(function(i, elem){
					var jIdName = elem.id;
					var jIdx = jIdName.replace("idchkSelect_","");
					$('#idtdBikou_' + jIdx).html('');
				})
			}else{
				if (Number(jText)==100){
					//実行処理終了
					//再度検索処理
					asLoadExecute("#divMeisai_meisai",<%= P_CON_PHASE_SEARCH %>);
				}else if (Number(jText)>0 && Number(jText)<100){
					//5秒後に再度読み込み
					setTimeout( function() {
						asLoadExecute('#divShimeExe', '<%= P_CON_PHASE_EXE_RUNNING %>');
					}, 5000);
				}else{
					//処理率が正しく取得できない場合
					var jHtml = '';
					jHtml += '<table width="90%">'
					jHtml += '<tr><td class="cell_center">'
					jHtml += '<span class="forMessage">締処理に失敗しました。</span>'
					jHtml += '</td></tr>'
					jHtml += '</table>'
					$('#divShimeExe').html(jHtml);
					$('#divShimeExe').show();
				}
			}
			break;
	}
}

//明細入力チェック処理
function afMeisaiCheck(){

	//どれか一つチェックされていること
	if ($('input[name=chkSelect]:checked').length==0){
		alert('締対象を選択してください。');
		return false;
	}

	return true;
}


//-->
</script>
<%
End Sub
%>

<!-- meisai_js.asp -->
<%
'************************************************************************
'* ファイル名   : meisai_js.asp
'* 機能概要     : 共通JavaScript関数
'* 備考         :
'* 更新履歴     : 2012/04/27 Rev 12.4.27 新規作成 by 橋本
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 15.1.8   1日が祝日だとJSエラーとなるバグ修正 by 鈴木
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
Sub asCreateMeisaiJavascript()
'************************************************************************
'*  関数名      : Sub asCreateMeisaiJavascript() 
'*  機能概要    : JavaScript関数
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.4.27 新規作成 by 橋本
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
	Call cfFormatNumber
	Call cfChgStrToNum
	Call cfChgNumToStr
	Call cfFmtPoint
	
%>
	<script Language="JavaScript">
	<!--
		
	<% Call csFuncIsBlank %>
	<% Call csFuncToHankaku %>
	<% Call csFuncIsNumeric %>
	<% Call csFuncIsNumeric2 %>
	
	//-------------------------------------------
	// 明細画面
	//-------------------------------------------
	
	//人件費予算一括設定画面を擬似ﾎﾟｯﾌﾟｱｯﾌﾟ表示
	function asjOpenJinkenhiSet() {
		//入力項目初期化
		$("#idTxtJinkenhiRitsu").val("");
		//表示
		cfOpenPopup("divJinkenhiSetArea",200,300);		
	}
	
	//原価予算一括設定画面を擬似ﾎﾟｯﾌﾟｱｯﾌﾟ表示
	function asjOpenGenkaSet() {
		//入力項目初期化
		$("#idTxtGenkaGokei").val("");
		$("#idTxtYoubi0").val("");
		$("#idTxtYoubi1").val("");
		$("#idTxtYoubi2").val("");
		$("#idTxtYoubi3").val("");
		$("#idTxtYoubi4").val("");
		$("#idTxtYoubi5").val("");
		$("#idTxtYoubi6").val("");
		$("#idSelToujitsu").val("1");
		$("#idSelZenjitsu").val("1");
		//表示
		cfOpenPopup("divGenkaSetArea",200,100);
	}
	
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	//Enterキーでフォーカス移動(PCのみ)
	$(document).bind("keydown",
	function (e) {
		if(cfIsKeyPressEnter(event))	{
			if((event.srcElement.id).indexOf("idTxtJinkenhiYosan") != -1) {
				//当年人件費予算金額でEnterが押された場合
				var i = (event.srcElement.id).slice(18);
          
				//最後の行かどうか？
				i = Number(i) + 1;
				
				if(document.getElementById("idTxtJinkenhiYosan" + i) == undefined) {
					//1行目へフォーカス移動
					document.getElementById("idTxtJinkenhiYosan1").focus();
				} else {
					document.getElementById("idTxtJinkenhiYosan" + i).focus();
				}
			} else if((event.srcElement.id).indexOf("idTxtGenkaYosan") != -1) {
				//当年原価予算金額でEnterが押された場合
				var i = (event.srcElement.id).slice(15);
				//最後の行かどうか？
				i = Number(i) + 1;
				if(document.getElementById("idTxtGenkaYosan" + i) == undefined) {
					//1行目へフォーカス移動
					document.getElementById("idTxtGenkaYosan1").focus();
				} else {
					document.getElementById("idTxtGenkaYosan" + i).focus();
				}
			}
		}
	});
	<% End If %>

	//明細「×」ボタン押下
	function asjClickCellClose(jIdx){

		asjToggleDetail(jIdx, false);
		
		// 表示状態をCookieに保存
		asjSaveColumnHideInfo(jIdx, false);
	}
	
	//明細開閉処理
	function asjToggleDetail(jIdx, jShow) {
		$(".cell_Closable" + jIdx).toggle(jShow);
	}
	
	//全項目表示ボタン押下
	function asjClickAllDispBtn() {
		var i;
		var jInitVal;
		
		for(i = 1; i <= 12; i++) {
			if(i != 8 || i != 9) {
				asjToggleDetail(i,true);
			}
		}
		
		//Cookieの削除(全て「表示」で登録し直す)
		jInitVal = "000000000000"
		csSetCookie("HideDetail_TAF950", jInitVal);
	}

	//明細開閉用Cookie値登録
	function asjSaveColumnHideInfo(vIdx, vShow) {
		// vShow ⇒ true:表示 / false:非表示

		// Cookieより表示制御状態を取得
		var jVal = csGetCookie("HideDetail_TAF950");
		
		if (jVal == "") {
			// 値が取れない場合、初期値をセット(フラグ=0=全て表示)
			jVal = "000000000000";
		}
		
		var newVal = "";
		for ( var i = 1; i <= 12; i++ ){
			// 表示状態を保存するCookie配列を生成
			if (i == vIdx) {
				// 選択番目の場合、表示状態をセット(trueなら0を、falseなら1をセット)
				newVal = newVal + (vShow ? "0" : "1");
			} else {
				// 選択番目以外の場合、Cookieから取得した値をセット
				newVal = newVal + jVal.charAt(i-1);
			}
		}
		
		// 値をCookieに保存する
		csSetCookie("HideDetail_TAF950", newVal);
	}
	 
	//明細開閉用Cookie値取得
	function asjGetColumnHideInfo(vIdx) {
		// Cookieより設定値を取得
		var xVal = csGetCookie("HideDetail_TAF950");
		
		if (xVal == null) {
			return true;
		}
		
		// 指定Index番目の値を返す(1:表示 / 0:非表示)
		return (xVal.charAt(vIdx-1) != "1");
	}
	
	//入力チェック
	function afIsNumeric(chkVal,seisuKeta,syosuKeta,flg)
	{
		var dotChk = 0;
		var seisu = 0;
		var syosu = 0;
		var i = 0;
		
		//半角全角スペースを削除
		while(chkVal.search("[ 　]")!=-1) {
			chkVal = chkVal.replace(" ", "").replace("　", "");
		}
			
		//先頭が"0"なら取り除く
		while(chkVal.charAt(i) == "0") {
		  chkVal = chkVal.slice(1,99)
		}
		if(chkVal == "" && chkVal != "") {
		  chkVal = "0";
		}
		  
		//先頭が"."なら0を先頭に加える
		if(chkVal.charAt(0) == ".") {
			chkVal = "0" + chkVal;
		}
		  
		//最後が"."なら"."を取り除く
		if(chkVal.charAt(chkVal.length) == ".") {
			chkVal = chkVal.slice(1,eval(chkVal.length) - 1);
		}
		
		//チェック開始
		for (i=0; i<chkVal.length; i++) {
			if("0123456789.".indexOf(chkVal.charAt(i),0) < 0) {
				if(flg == "1") {
					alert("正しい数値を入力してください");
				}
				return false;
			}
			if(chkVal.charAt(i) == ".") {
				dotChk = dotChk + 1;
			}
			if(dotChk == 2) {
				if(flg == "1") {
					alert("正しい数値を入力してください");
				}
				return false;
			}
		}
		  
		seisu = Math.floor(chkVal)
		if(("" + seisu).length > seisuKeta) {
			if(flg == "1") {
		  		alert("規定以上の数値を入力しています");
		  	}
		  	return false;
		}
		syosu = eval(chkVal.length) - eval(("" + seisu).length) - 1
		if (syosu > syosuKeta) {
		  	if (syosuKeta == 0)	{
		  		if(flg == "1") {
		  			alert("小数は入力できません");
		  		}
		  	} else {
		  		if(flg == "1") {
		  			alert("小数部分は" + syosuKeta + "桁以内です");
		  		}
		    }
		  	return false;
		  }
		  return true;
	}
	
	
	//当年人件費予算の計算
	function afjJinkenhiYosanProc(row,flg) {
		var wkData;
		var errFlg;
		var i;
		
		errFlg = false;
		

		//未入力の場合は0を設定
		if($("#idTxtJinkenhiYosan" + row).val() == "" || $("#idTxtJinkenhiYosan" + row).val() == "0") {
			$("#idTxtJinkenhiYosan" + row).val("0");
			wkData = "0";
		}

		//入力値を退避
		if($("#idTxtJinkenhiYosan" + row).val() != "0") {
			wkData = $("#idTxtJinkenhiYosan" + row).val().split(",").join("");
			
			//全角⇒半角へ変換
  			if(!csFuncToHankaku($("input[name=txtJinkenhiYosan" + row + "]")[0])) {
  				//エラーフラグ
  				$("#idHidJinkenhiErrFlg" + row).val("1");
  				return false;
  			}
  		
  			//999999999以上が入力された場合
  			if(cfChgStrToNum($("input[name=txtJinkenhiYosan" + row + "]")) > 999999999) {
  				//エラーフラグ
  				$("#idHidJinkenhiErrFlg" + row).val("1");
  				
  				if(flg == "1") {
  					//エラーメッセージ
  					alert(cfReplaceMessage(MSG_ERR005,"9"));
  					$("input[name=txtJinkenhiYosan" + row + "]").focus();
  				}
  				
  				return false;
  			}
  		
  			//0未満が入力された場合
  			if(cfChgStrToNum($("#idTxtJinkenhiYosan" + row).val()) < 0) {
  				//エラーフラグ
  				$("#idHidJinkenhiErrFlg" + row).val("1");
  				
  				if(flg == "1") {
  					//エラーメッセージ
  					alert(cfReplaceMessage(MSG_ERR006,"0"));
  					$("input[name=txtJinkenhiYosan" + row + "]").focus();
  				}
  				  
  				return false;
  			}
  			
  			//既存共通関数csFuncIsNumeric2の代替
  			if(!afIsNumeric($("#idTxtJinkenhiYosan" + row).val().split(",").join(""),9,0,flg)) {
  				//エラーフラグ
  				$("#idHidJinkenhiErrFlg" + row).val("1");
  				
  				if(flg == "1") {
  					$("input[name=txtJinkenhiYosan" + row + "]").focus();
  				}
  				return false;
  			}
  			
  			$("#idHidJinkenhiErrFlg" + row).val("0");
  		}
		
		if (flg == 0) {
  			//編集処理
  			afjHensyuProc("idTxtJinkenhiYosan");
  			$("input[name=txtJinkenhiYosan" + row + "]").val(wkData);
 			//カンマ編集
  			cfFormatNumber($("input[name=txtJinkenhiYosan" + row + "]")[0],9,0,1,false);
		
		}

  		return true;
	}
	

	
	//当年原価予算の計算
	function afjGenkaYosanProc(row,flg) {
		var wkData;
		var errFlg;
		var i;
		
		errFlg = false;
		
		//未入力の場合は0を設定
		if($("#idTxtGenkaYosan" + row).val() == "" || $("#idTxtGenkaYosan" + row).val() == "0") {
			$("#idTxtGenkaYosan" + row).val("0");
			wkData = "0";
		}
		
		//入力値チェック
		if($("#idTxtGenkaYosan" + row).val() != "0") {
			wkData = $("#idTxtGenkaYosan" + row).val().split(",").join("");
		
			//全角⇒半角へ変換
  			if(!csFuncToHankaku($("input[name=txtGenkaYosan" + row + "]")[0])) {
  				//エラーフラグ
  				$("#idHidGenkaErrFlg" + row).val("1");
  			  return false;
  			}
  		
  			//999999999以上が入力された場合
  			if(cfChgStrToNum($("input[name=txtGenkaYosan" + row + "]")) > 999999999) {
  				//エラーフラグ
  				$("#idHidGenkaErrFlg" + row).val("1");
  				
  				if(flg == "1") {
  					//エラーメッセージ
  					alert(cfReplaceMessage(MSG_ERR005,"9"));
  					$("input[name=txtGenkaYosan" + row + "]").focus();
  				}
  				return false;
  			}
  		
  			//0未満が入力された場合
  			if(cfChgStrToNum($("#idTxtGenkaYosan" + row).val()) < 0) {
  				//エラーフラグ
  				$("#idHidGenkaErrFlg" + row).val("1");
  				
  				if(flg == "1") {
  					//エラーメッセージ
  					alert(cfReplaceMessage(MSG_ERR006,"0"));
  					$("input[name=txtGenkaYosan" + row + "]").focus();
  				}
  			  return false;
  			}
  		
  			//既存共通関数csFuncIsNumeric2の代替
  			if(!afIsNumeric($("#idTxtGenkaYosan" + row).val().split(",").join(""),9,0,flg)) {
  				//エラーフラグ
  				$("#idHidGenkaErrFlg" + row).val("1");
  				if(flg == "1") {
  					$("input[name=txtGenkaYosan" + row + "]").focus();
  				}
  				return false;
  			}
  			$("#idHidGenkaErrFlg" + row).val("0");
  		}
  		
  		if (flg == 0) {
  			//編集処理
  			afjHensyuProc("idTxtGenkaYosan");
  			$("input[name=txtGenkaYosan" + row + "]").val(wkData);
  			//カンマ編集
  			cfFormatNumber($("input[name=txtGenkaYosan" + row + "]")[0],9,0,1,false);
  		}
  		return true;
	}
	
	 //当年予算の合計と比率の計算
	function afjHensyuProc(xObjId) {
		var labelId;
  		var sum;
  		var xHiritsu;
  		var xGenkaritsu;
  		var i;
    	var xValue;
    	var labelId_hid;
    	
  		sum = 0;
  		xValue = 0;
  		
  		//隠し項目のラベルをセット
  		if (xObjId == "idTxtJinkenhiYosan") {
  			labelId_hid = "#idHidJinkenhiErrFlg";
  		}else {
  			labelId_hid = "#idHidGenkaErrFlg";
  		}
  		
  		
  		//合計当年予算の算出
  		for (i = 1; i <= Number(meisaiCnt); i++) {
  			//エラーフラグがたっていないものだけ計算する
  			if ($(labelId_hid + i).val() == "0") {
  				sum = Number(sum) + Number($("#"+ xObjId + i).val().split(",").join(""));
  			}
  		}
  		
  		labelId = xObjId.replace("Txt","Lbl") + "Total";
  		eval(labelId).innerText = cfChgNumToStr(sum,1);
 		
  		if(xObjId == "idTxtJinkenhiYosan") {
  			//当年人件費予算費率の再計算(当年人件費予算 / 当年売上予算 * 100)
			for(i = 1;i <= meisaiCnt; i++) {
			
				//エラーフラグがたっていないものだけ計算する
  				if ($("#idHidJinkenhiErrFlg" + i).val() == "0") {
  			
					labelId = "idLblJinkenhiRitsu" + i;
				
					//売上予算(ラベル)から空白除去
					if(eval("idLblUriageYosan" + i).innerText.search("[ 　]") != -1) {
						eval("idLblUriageYosan" + i).innerText = eval("idLblUriageYosan" + i).innerText.replace(" ", "").replace("　", "");
					}
				
					//0でない場合、計算
					if(eval("idLblUriageYosan" + i).innerText != 0) {

						xValue = String(Math.round(Number($("#idTxtJinkenhiYosan" + i).val().split(",").join("")) / eval("idLblUriageYosan" + i).innerText.split(",").join("") * 100 * 10) / 10);
				
						//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
						if (xValue.indexOf(".") == -1) {
							xValue = xValue + ".0";
						}
				
						eval(labelId).innerText = xValue + " %";
					}
  				}
			}
			
			//当年予算人件費率(合計)の再計算
			labelId = "idLblJinkenhiRitsu" + 0;
		
			//売上予算(ラベル)から空白除去
			if(eval("idLblUriageYosan" + 0).innerText.search("[ 　]") != -1) {
				eval("idLblUriageYosan" + 0).innerText = eval("idLblUriageYosan" + 0).innerText.replace(" ", "").replace("　", "");
			}
			//0でない場合、空白除去
			if(eval("idLblUriageYosan" + 0).innerText.split(",").join("") != 0) {			
				xValue = String(Math.round( sum / eval("idLblUriageYosan" + 0).innerText.split(",").join("") * 100 * 10) / 10);
				//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
				if (xValue.indexOf(".") == -1) {
					xValue = xValue + ".0";
				}
				eval(labelId).innerText = xValue + " %";
			} else {
				eval(labelId).innerText = "0.0 %";
			}
			
		} else {
		
			
			for(i = 1;i <= meisaiCnt; i++) {
			
				//エラーフラグがたっていないものだけ計算する
  				if ($("#idHidGenkaErrFlg" + i).val() == "0") {
  				
 					//①原価費構成比の再計算(当年原価予算 / 当年売上予算の合計 * 100)
					labelId = "idLblGenkahiKouseihi" + i;
					if (sum == 0) {
						xValue = "0.0";
					}else{
						xValue = String(Math.round(Number($("#idTxtGenkaYosan" + i).val().split(",").join("")) / sum * 100 * 10) / 10);
				
						//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
						if (xValue.indexOf(".") == -1) {
							xValue = xValue + ".0";
						}
					}
				
					eval(labelId).innerText = xValue + " %";
				
					//②原価率の再計算(当年原価予算 / 当年売上予算 * 100)
					labelId = "idLblGenkaRitsu" + i;
					//売上予算(ラベル)から空白除去
					if(eval("idLblUriageYosan" + i).innerText.search("[ 　]") != -1) {
						eval("idLblUriageYosan" + i).innerText = eval("idLblUriageYosan" + i).innerText.replace(" ", "").replace("　", "");
					}
				
					//0でない場合、計算
					if(eval("idLblUriageYosan" + i).innerText != 0) {
				
						xValue = String(Math.round(Number($("#idTxtGenkaYosan" + i).val().split(",").join("")) / eval("idLblUriageYosan" + i).innerText.split(",").join("") * 100 * 10) / 10);
						//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
						if (xValue.indexOf(".") == -1) {
							xValue = xValue + ".0";
						}
						
						eval(labelId).innerText = xValue + " %";
						
					}
				}
			}

			//原価率(合計)の再計算
			labelId = "idLblGenkaRitsu" + 0;
		
			//売上予算(ラベル)から空白除去
			if(eval("idLblUriageYosan" + 0).innerText.search("[ 　]") != -1) {
				eval("idLblUriageYosan" + 0).innerText = eval("idLblUriageYosan" + 0).innerText.replace(" ", "").replace("　", "");
			}
			//0でない場合、空白除去
			if(eval("idLblUriageYosan" + 0).innerText.split(",").join("") != 0) {			
				xValue = String(Math.round( sum / eval("idLblUriageYosan" + 0).innerText.split(",").join("") * 100 * 10) / 10);
				//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
				if (xValue.indexOf(".") == -1) {
					xValue = xValue + ".0";
				}
				eval(labelId).innerText = xValue + " %";
			} else {
				eval(labelId).innerText = "0.0 %";
			}	

		}
	}
	
	//更新実行
	function asjOnclickUpdate() {
		var selIdx;
		var data;
		var i;
	
		
		//入力チェック(当年人件費予算)
		for(i = 1;i <= meisaiCnt; i++) {
			//入力チェック(当年人件費予算)
			if(!afjJinkenhiYosanProc(i,"1")) {
				return false;
			}
			
			//入力チェック(当年原価予算)
			if(!afjGenkaYosanProc(i,"1")) {
				return false;
			}
		}
		
	
		selIdx = $("#idTenpoSelector option:selected").val();
		
		if(confirm(MSG_COMF003)) {
		
		
			$("#imgUpdate").hide();
			$("#imgSearch").hide();
			
			//実行フラグ
			$("#idHidUpdateFlg").val("2");
				
			//店舗コード
			for(i=0;i<<%=apIntTenpoCnt + 1%>;i++) {
				data = $("#idHidTenpoList" + i).val().split(":");
				if(data[0] == selIdx) {
					$("input[name='hidSelTenpoCd']").val(data[2]);
					break;
				}
			}
			$("#idFrmMeisai").submit();
		}
	}
	
	//-------------------------------------------
	// 人件費予算一括設定画面
	//-------------------------------------------
	
	//入力チェック
	function afjInputCheckJinkenhi() {
		
		//未入力の場合、0を設定
		if($("input[name=txtJinkenhiRitsu]").val() == "") {
			$("input[name=txtJinkenhiRitsu]").val("0");
		}
		
		//数値チェック
		if(!csFuncIsNumeric($("input[name=txtJinkenhiRitsu]")[0])) {
			return false;
		}
		
		//マイナスチェック
		if (frmJinkenhiSet.txtJinkenhiRitsu.value.charAt(0) == "-"){
			alert("正しい数値を入力してください");
			frmJinkenhiSet.txtJinkenhiRitsu.focus();
			return false;
		}
		
		//桁数チェック(整数3桁、小数1桁)
		if(!csFuncIsNumeric2(frmJinkenhiSet.txtJinkenhiRitsu,3,1)) {
			return false;
		}
		
		if(!confirm("編集している内容が、上書きされますがよろしいですか？")) {
			return false;
		}
		
		//計算処理
		afjCalcJinkenhi();
		
		//ﾎﾟｯﾌﾟｱｯﾌﾟを閉じる
		cfClosePopup();
	}
	
	//計算処理
	function afjCalcJinkenhi() {
		var i;
		var result;
		var labelId;
		var sum;
		var xValue;
		
		//各日の当年人件費予算を計算
		for(i = 1;i <= meisaiCnt; i++)  {
			labelId = "idLblUriageYosan" + i;
			//売上予算*人件費案分比率(四捨五入)
			result = Math.round(eval(labelId).innerText.split(",").join("") * $("#idTxtJinkenhiRitsu").val() / 100);
			$("#idTxtJinkenhiYosan" + i).val(cfChgNumToStr(result,1));
		}
		
		//合計
		afjHensyuProc("idTxtJinkenhiYosan");
		
		xValue = $("#idTxtJinkenhiRitsu").val();
		//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
		if (xValue.indexOf(".") == -1) {
			xValue = xValue + ".0";
		}

		//当年人件費予算費率の再計算(ポップアップ画面で設定した率をそのまま表示)
		for(i = 1;i <= meisaiCnt; i++)  {
		
			labelId = "idLblJinkenhiRitsu" + i;
			
			if(eval("idLblUriageYosan" + i).innerText != 0) {
				eval(labelId).innerText = xValue + " %";
			}else{
				eval(labelId).innerText = " 0.0%";
			}
			
			
		}
	}
	
	//-------------------------------------------
	// 原価予算一括設定画面
	//-------------------------------------------
	
	//入力チェック
	function afjInputCheckGenka() {
		var i;
		var sum;
		
		//★★★原価予算月合計の入力チェック★★★
		//未入力チェック
		if(!csFuncIsBlank($("input[name=txtGenkaGokei]")[0],"原価予算月合計")) {
		  $("input[name=txtGenkaGokei]").focus();
		  return false;
		}

		//数値チェック
		if(!csFuncIsNumeric($("input[name=txtGenkaGokei]")[0])) {
			return false;
		}
		
		//マイナスチェック
		if ($("input[name=txtGenkaGokei]").val().charAt(0) == "-"){
			alert("正しい数値を入力してください");
			$("input[name=txtGenkaGokei]").focus();
			return false;
		}
		
		//桁数チェック(整数9桁)
		if(!csFuncIsNumeric2($("input[name=txtGenkaGokei]")[0],9,0)) {
			return false;
		}
		
		//★★★曜日別比率の入力チェック★★★
		//未入力チェック
		//for(i = 0; i < 7; i++) {
			//if(!csFuncIsBlank($("input[name=txtYoubi" + i + "]")[0],"曜日別比率")) {
				//$("input[name=txtYoubi" + i + "]").focus();			
				//return false;
			//}
		//}
		
		//数値チェック
		for(i = 0; i < 7; i++) {
		    if($("input[name=txtYoubi" + i + "]").val()==""){
				$("input[name=txtYoubi" + i + "]").val("0.0");
		    }
			if(!csFuncIsNumeric($("input[name=txtYoubi" + i + "]")[0])) {
				return false;
			}
		}
		
		//マイナスチェック
		for(i = 0; i < 7; i++) {
			if ($("input[name=txtYoubi" + i + "]").val().charAt(0) == "-"){
				alert("正しい数値を入力してください");
				$("input[name=txtYoubi" + i + "]").focus();
				return false;
			}
		}
		
		//桁数チェック(整数3桁、小数1桁)
		for(i = 0; i < 7; i++) {
			if(!csFuncIsNumeric2($("input[name=txtYoubi" + i + "]")[0],3,1)) {
				return false;
			}else{
			$("input[name=txtYoubi" + i + "]").val(cfFmtPoint($("input[name=txtYoubi" + i + "]").val(),1));
			}
		}
		
		sum = 0;
		//合計チェック
		for(i = 0; i < 7; i++) {
			sum = sum + cfChgStrToNum($("input[name=txtYoubi" + i + "]").val());
		}
		if(sum != 100) {
			alert("合計が100%になるよう入力してください。");
			$("input[name=txtYoubi0]").focus();
			return false;
		}
			
		if(!confirm("編集している内容が、上書きされますがよろしいですか？")) {
			return false;
		}
		
		//計算処理
		afjCalcGenka();
		
		//ﾎﾟｯﾌﾟｱｯﾌﾟを閉じる
		cfClosePopup();
	}
	
	//計算処理
	function afjCalcGenka() {
		var i;
		var j;
		var result;
		var labelId;
		var sum;
		var calcSum;
		var syukuToujitsu;
		var syukuZenjitsu;
		var hiritsu = new Array(meisaiCnt);
		var youbi = new Array(meisaiCnt);
		var hiritsuTotal;
		var calcVal;
		var nengetsuhi;
		var syukusaijitsu;
		var xValue;
		
		//比率を降順にソート
		var hiritsuSort = new Array($("#idTxtYoubi0").val(),
		                            $("#idTxtYoubi1").val(),
		                            $("#idTxtYoubi2").val(),
		                            $("#idTxtYoubi3").val(),
		                            $("#idTxtYoubi4").val(),
		                            $("#idTxtYoubi5").val(),
		                            $("#idTxtYoubi6").val());
		
		hiritsuSort.sort(function(a, b) {
			return (parseInt(a) < parseInt(b)) ? 1 : -1;
		});
		
		//祝祭日当日の扱い
		syukuToujitsu = $("#idSelToujitsu option:selected").text().substring(0,1);
		//祝祭日前日の扱い
		syukuZenjitsu = $("#idSelZenjitsu option:selected").text().substring(0,1);
		
		hiritsuTotal = 0.0;
		
		//曜日ごとに比率をセット
		for(i = 1;i <= meisaiCnt;i++) {	
			//半角全角スペースを削除
			youbi[i] = eval("idLblYoubi" + i).innerText;
			if(youbi[i].search("[ 　]") != -1) {
				youbi[i] = youbi[i].replace(" ", "").replace("　", "");
			}
			
			hiritsu[i] = afjSetYoubiHiritsu(youbi[i]);
			
			hiritsuTotal = hiritsuTotal + parseFloat(hiritsu[i]);
		}
		
		//祝祭日を考慮
		for(i = 1;i <= meisaiCnt;i++) {
			nengetsuhi = $("#idHidNengetsuhi" + i).val();
			if($("#idHidNengetsuhi" + i).val().search("[ 　]") != -1) {
				nengetsuhi = $("#idHidNengetsuhi" + i).val().replace(" ", "").replace("　", "");
			}
			
			if($("#idHidSyukusaiCnt").val() > 0 ) {
				for(j = 0;j < $("#idHidSyukusaiCnt").val(); j++) {
					syukusaijitsu = $("#idHidSyukuSaiJitsu" + j).val();
					//半角全角スペースを削除
					if(syukusaijitsu.search("[ 　]") != -1) {
						syukusaijitsu = syukusaijitsu.replace(" ", "").replace("　", "");
					}

					if(nengetsuhi == syukusaijitsu) {
						
						if (i > 1) {
						    //祝祭日前日の扱い
						    youbi[i-1] = syukuZenjitsu;
						    //該当する日の比率をいったん減算
						    hiritsuTotal = hiritsuTotal - parseFloat(hiritsu[i-1]);
						    //比率を取得しなおす
						    hiritsu[i-1] = afjSetYoubiHiritsu(youbi[i-1]);
						    //比率を加算
						    hiritsuTotal = hiritsuTotal + parseFloat(hiritsu[i-1]);
						}
						
						//祝祭日当日の扱い
						youbi[i] = syukuToujitsu;
						//該当する日の比率をいったん減算
						hiritsuTotal = hiritsuTotal - parseFloat(hiritsu[i]);
						//比率を取得しなおす
						hiritsu[i]   = afjSetYoubiHiritsu(youbi[i]);
						//比率を加算
						hiritsuTotal = hiritsuTotal + parseFloat(hiritsu[i]);
					}
				}
			}
		}
		
		//原価予算月合計
		sum = $("#idTxtGenkaGokei").val().split(",").join("");
		
		calcSum = 0;
		//各日の当年原価予算を計算
		for(i = 1;i <= meisaiCnt; i++) {
			if(sum == 0) {
				result = 0;
			} else {
				result = Math.round(sum * hiritsu[i] / hiritsuTotal);
			}
			calcSum = calcSum + Number(result);
			$("#idTxtGenkaYosan" + i).val(cfChgNumToStr(result,1));
		}
		
		//案分した結果の合計≠原価予算月合計の場合、調整する
		while(Number(calcSum) != Number(sum)) {
			if(Number(calcSum) < Number(sum)) {
				for(i = 0;i < 7; i++) {
					for(j = 1;j <= meisaiCnt; j++) {
						if(hiritsu[j] == hiritsuSort[i]) {
							//1を加算
							calcVal = Number($("#idTxtGenkaYosan" + j).val().split(",").join("")) + 1;
							$("#idTxtGenkaYosan" + j).val(cfChgNumToStr(calcVal,1));
							calcSum++;
							if(Number(calcSum) == Number(sum)) {
								break;
							}
						}
					}
					if(Number(calcSum) == Number(sum)) {
						break;
					}
				}
			} else if(Number(calcSum) > Number(sum)) {
				for(i = 0;i < 7; i++) {
					for(j = 1;j <= meisaiCnt; j++) {
						if(hiritsu[j] == hiritsuSort[i]) {
							//1を減算
							calcVal = Number($("#idTxtGenkaYosan" + j).val().split(",").join("")) - 1;
							$("#idTxtGenkaYosan" + j).val(cfChgNumToStr(calcVal,1));
							calcSum--;
							if(Number(calcSum) == Number(sum)) {
								break;
							}
						}
					}
					if(Number(calcSum) == Number(sum)) {
						break;
					}
				}
			}
		}
		//合計
		afjHensyuProc("idTxtGenkaYosan");
		
		sum = idLblGenkaYosanTotal.innerText.split(",").join("");
		
		//原価費構成比の再計算
		for(i = 1;i <= meisaiCnt; i++) {
			labelId = "idLblGenkahiKouseihi" + i;
			
			if (sum == 0) {
				xValue = "0.0";
			}else{
			
				xValue = String(Math.round(Number($("#idTxtGenkaYosan" + i).val().split(",").join("")) / sum * 100 * 10) / 10);
				//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
				if (xValue.indexOf(".") == -1) {
					xValue = xValue + ".0";
				}
			}
			eval(labelId).innerText = xValue + " %";
			
		}
		
		//原価率の再計算
		for(i = 1;i <= meisaiCnt; i++) {
			labelId = "idLblGenkaRitsu" + i;
			//売上予算(ラベル)から空白除去
			if(eval("idLblUriageYosan" + i).innerText.search("[ 　]") != -1) {
				eval("idLblUriageYosan" + i).innerText = eval("idLblUriageYosan" + i).innerText.replace(" ", "").replace("　", "");
			}
			//0でない場合、空白除去
			if(eval("idLblUriageYosan" + i).innerText.split(",").join("") != 0) {
				xValue = String(Math.round(Number($("#idTxtGenkaYosan" + i).val().split(",").join("")) / eval("idLblUriageYosan" + i).innerText.split(",").join("") * 100 * 10) / 10);
				//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
				if (xValue.indexOf(".") == -1) {
					xValue = xValue + ".0";
				}
				eval(labelId).innerText = xValue + " %";
			} else {
				eval(labelId).innerText = "0.0 %";
			}
		}
		
		//原価率(合計)の再計算
		labelId = "idLblGenkaRitsu" + 0;
		
		//売上予算(ラベル)から空白除去
		if(eval("idLblUriageYosan" + 0).innerText.search("[ 　]") != -1) {
			eval("idLblUriageYosan" + 0).innerText = eval("idLblUriageYosan" + 0).innerText.replace(" ", "").replace("　", "");
		}
		//0でない場合、空白除去
		if(eval("idLblUriageYosan" + 0).innerText.split(",").join("") != 0) {			
			xValue = String(Math.round( sum / eval("idLblUriageYosan" + 0).innerText.split(",").join("") * 100 * 10) / 10);
			//ちょうど割り切れた数字は".0"を付ける(1⇒1.0)
			if (xValue.indexOf(".") == -1) {
				xValue = xValue + ".0";
			}
			eval(labelId).innerText = xValue + " %";
		} else {
			eval(labelId).innerText = "0.0 %";
		}		

		
	}
	
	//曜日ごとに比率を設定
	function afjSetYoubiHiritsu(jYoubi) {
		var hiritsu;
		
		if(jYoubi == "日") {
			hiritsu = $("#idTxtYoubi0").val();
		} else if (jYoubi == "月") {
			hiritsu = $("#idTxtYoubi1").val();
		} else if (jYoubi == "火") {
			hiritsu = $("#idTxtYoubi2").val();
		} else if (jYoubi == "水") {
			hiritsu = $("#idTxtYoubi3").val();
		} else if (jYoubi == "木") {
			hiritsu = $("#idTxtYoubi4").val();
		} else if (jYoubi == "金") {
			hiritsu = $("#idTxtYoubi5").val();
		} else if (jYoubi == "土") {
			hiritsu = $("#idTxtYoubi6").val();	
		}
		
		return hiritsu;
	}
	
	-->
	</script>

<% End Sub %>

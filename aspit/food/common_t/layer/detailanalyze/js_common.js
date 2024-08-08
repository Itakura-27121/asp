$(function(){		
	// 詳細分析設定ボタン押下時処理
	$("#imgDetail").click(function(){
		csMakeDetailAnalyzeDisplay();
	});
})

// 更新リビジョン
var COMMON_T_GIF_REVISION = "24.7.25";

//画面作成
function csMakeDetailAnalyzeDisplay(){

var i;             //全体カウント用
var j;             //行内カウント用
var k;             //最終行ボタン数特定用
var l;             //最終行ボタン数特定用
var recodcount;    //実際の行数
var lastrowno;     //実際の最終行の列数

recodcount = document.frmShousai.hidRecord.value;
lastrowno  = document.frmShousai.hidLastRowNo.value;

var jHtml = "";
	jHtml = jHtml + "<form name=frmDetailAnalyze>"
	jHtml = jHtml + "        </td>"
	jHtml = jHtml + "  <div class='divKensakuFrame' style='width:auto;margin:5px; padding:2px;'>"
	jHtml = jHtml + "    <table width=100% border=0 >"
	jHtml = jHtml + "      <tr>"	
	jHtml = jHtml + "        <td>"	
	jHtml = jHtml + "        </td>"
	jHtml = jHtml + "        <td>"	
	jHtml = jHtml + "        </td>"
	jHtml = jHtml + "        <td width=100% nowrap  align='right'><img src='../../common_t/images/button/PdfClose.gif' alt='閉じる' onclick='cfClosePopup();' style='cursor:pointer;'></td>"
	jHtml = jHtml + "      </tr>"
	jHtml = jHtml + "    </table>"
	jHtml = jHtml + "    <br>"
	jHtml = jHtml + "    <table width=100% border=0 >"
	jHtml = jHtml + "      <tr>"	
	jHtml = jHtml + "        <td>"	
	jHtml = jHtml + "        </td>"
	jHtml = jHtml + "        <td>"	
	jHtml = jHtml + "        </td>"
	jHtml = jHtml + "        <td>"	
	jHtml = jHtml + "        </td>"
	jHtml = jHtml + "      </tr>"
	jHtml = jHtml + "      <tr>"	
	jHtml = jHtml + "        <td>"	
	jHtml = jHtml + "        </td>"
	jHtml = jHtml + "        <td>"	
	jHtml = jHtml + "      </tr>"
	jHtml = jHtml + "      <tr>"	
	jHtml = jHtml + "		<td class='cell_header'  colspan='3' align='center'><font color='white'>ﾒﾆｭｰ別、時間別等の詳細なデータでの分析を行う<tont></td>"
	jHtml = jHtml + "      </tr>"
	jHtml = jHtml + "      	<div class='MenuListArea_MenuButtonLine'>"
	k = 0;
	j = 0;
	l = 0;
	for (i=0; i<recodcount; i++) {	
		jHtml = jHtml + "        <tr>"
		if (i > 0) {
			k = k + 3 ; //開始データ特定するために行数に+2する
		}
		l = k + 3;          //終了データ特定用初期値は3
		if (i == (recodcount-1)) {//最終行の場合は、ボタン数分のみループする
			l = eval(k + "+" + lastrowno);
		}
		for (j=k; j<l; j++) {
			var btURL = document.frmShousai['btURL['+ j + ']'].value;
			jHtml = jHtml + "            <td align='center'>"
			jHtml = jHtml + "            <div style='background-image:url(../../../food/common_t/images/button/PortalMenulist.gif?Rev=" & COMMON_T_GIF_REVISION & ");width:180px;height:35px;margin:5px 5px 5px 5px;float:left;' >"
			jHtml = jHtml + "            <table onclick=asSubmitNexpage('" +  btURL + "');><tr><td style='font-size:10pt; height:35px; color:navy; font-weight:bold; text-align:center; vertical-align:middle;cursor:pointer;'>" + document.frmShousai['btName['+ j + ']'].value + "</td></tr></table>"
			jHtml = jHtml + "            </div>"
			jHtml = jHtml + "            </td>"
		}	
		jHtml = jHtml + "        </tr>"	
	}	
	jHtml = jHtml + "      	</div>"
	jHtml = jHtml + "    </table>"
	jHtml = jHtml + "  </div>"	
	jHtml = jHtml + "</form>"


if (document.frmShousai.hidCount.value==1){
	asSubmitNexpage(document.frmShousai['btURL[0]'].value);
	return;
}

	/* html設定 */
	document.getElementById('divDetailAnalyze').innerHTML = jHtml;
	/* html表示 */
	cfOpenPopup('divDetailAnalyze');
}


// ボタンサブミット処理
function asSubmitNexpage(url) {
  document.frmKensaku.action = url;
  document.frmKensaku.submit();
}
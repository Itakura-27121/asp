<!-- Revision 1.0.0 2003/03/05 javachk_manage -->
<%
'************************************************************************
'*  モジュール名　: JavaScript文記述(MANAGE)
'*  版数　　　　　: 001
'*  機能概要　　　: JavaScript関数をそのまま書き出します
'*  備考　　　　　: 
'*  更新履歴　　　: 2003/03/05 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<% sub csFuncChkBunruiId()
'************************************************************************
'*  関数名　　: sub csFuncChkBunruiId(txtBox,xName,xFlg)
'*  版数　　　: 001
'*  機能概要　: 分類IDチェック
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称, xFlg null許可
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
function csFuncChkBunruiId(txtBox,xName,xFlg)
{
	var xValue=txtBox.value;
	var ZenByte = "あ".length;
	var zenkaku = "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ";
	var hankaku = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";

	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}

	<%'ブランクチェック%>
	if (xFlg == "" || xFlg == false || xFlg == null){
		if (xValue == "") {	
			alert(xName + "を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
	}}
	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	<%'不正文字チェック%>
	for(cnt=0; cnt<xValue.length; cnt++){ 
		if(hankaku.indexOf(xValue.charAt(cnt),0) == -1){
			alert("不正な文字が使用されています");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	txtBox.value=xValue;
	return true;
	
}
<% end sub %>

<% sub csFuncChkProgramId()
'************************************************************************
'*  関数名　　: sub csFuncChkProgramId(txtBox,xName,xFlg)
'*  版数　　　: 001
'*  機能概要　: プログラムIDチェック
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称, xFlg null許可
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/03/10 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
function csFuncChkProgramId(txtBox,xName,xFlg)
{
	var xValue=txtBox.value;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９";
	zenkaku += "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ＿";
	var hankaku = "0123456789";
	hankaku += "abcdefghijklmnopqrstuvwxyz_";

	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}

	<%'ブランクチェック%>
	if (xFlg == "" || xFlg == false || xFlg == null){
		if (xValue == "") {	
			alert(xName + "を入力してください");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
	}}
	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	<%'不正文字チェック%>
	for(cnt=0; cnt<xValue.length; cnt++){ 
		if(hankaku.indexOf(xValue.charAt(cnt),0) == -1){
			alert("不正な文字が使用されています");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	txtBox.value=xValue;
	return true;
	
}
<% end sub %>

<% sub csFuncChkProgramId2()
'************************************************************************
'*  関数名　　: sub csFuncChkProgramId2(txtBox,xName,xFlg)
'*  版数　　　: 001
'*  機能概要　: プログラムIDチェック
'*  引数　　　: txtBox テキストボックス名, xName エラーメッセージ用名称, xFlg null許可
'*  戻り値　　: False 失敗
'*  備考　　　:
'*  更新履歴　: 2003/03/10 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
function csFuncChkProgramId2(txtBox,xName,xFlg)
{
	var xValue=txtBox.value;
	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９";
	zenkaku += "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ";
	var hankaku = "0123456789";
	hankaku += "abcdefghijklmnopqrstuvwxyz";

	<%'シングルクォーテーションを削除%>
	while(xValue.search("[']")!=-1){
		xValue=xValue.replace("'", "");
	}
	<%'ダブルクォーテーションを削除%>
	while(xValue.search('["]')!=-1){
		xValue=xValue.replace('"', '');
	}
	<%'両側半角全角スペースを削除%>
	while(xValue.charAt(0)==" "||xValue.charAt(0)=="　"){xValue = xValue.slice(1,99)}
	while(xValue.charAt(xValue.length-1)==" "||xValue.charAt(xValue.length-1)=="　"){xValue = xValue.slice(0,xValue.length-1)}

	for(cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(xValue.indexOf(chktarget) >= 0){
	    xValue = xValue.substring(0,xValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + xValue.substring(xValue.indexOf(chktarget)
	             + ZenByte,xValue.length);
	  }
	}
	<%'不正文字チェック%>
	for(cnt=0; cnt<xValue.length; cnt++){ 
		if(hankaku.indexOf(xValue.charAt(cnt),0) == -1){
			alert("不正な文字が使用されています");
			<%'ロックされていない場合のみセットフォーカス%>
			if(txtBox.disabled == false){
				txtBox.focus();
			}
			return false;
		}
	}
	txtBox.value=xValue;
	return true;
	
}
<% end sub %>

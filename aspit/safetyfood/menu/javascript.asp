<%
'************************************************************************
'*  ファイル名  : javascript.asp
'*  機能概要    : Javascript
'*  備考        :
'*  更新履歴    : 2008/11/04 Ver 001 新規作成  by 土井
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>

<script language="JavaScript">
<!--

var subWinKg;
//企業選択
function asjSubWinOpenKg(xMsgFlg)
{
	var url
	var option

	url = 'subwin_kigyo.asp?hidMsgFlg=' + xMsgFlg 
	option = 'width=520,height=400,top=150,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWinKg = window.open(url,'subWindow',option);
}
function asjSubWinCloseKg()
{
	if (subWinKg!=null){
		subWinKg.close();
	}
}

function asMasterInputChk(apintKbn,apstrAction)
{
	if (apintKbn!=<%=CON_SIIRE%>){
		if (frmKigyo.hidKigyoCD.value==""){
			parent.main.asOpenSearchWin(<%=CON_HONBU%>);
			return;}}
	else{
		if (frmShiiresaki.hidShiireCD.value==""){
			parent.main.asOpenSearchWin(<%=CON_SIIRE%>);
			return;}}
		
	frmMaster.action=apstrAction;
	frmMaster.submit();
}

function asOpenSearchWin(apintKbn)
{
	asWindowClose();
	
	var url
	var option
	url = '../subwin/AspSelect/serch.asp?hidPhase=' + apintKbn ;

	option = 'width=350,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option);
}
function asNameSet()
{
	parent.main.KigyoID.innerText=frmKigyo.hidKigyoName.value;
	parent.main.TenpoID.innerText=frmKigyo.hidTenpoName.value;
	parent.main.GyosyaID.innerText=frmShiiresaki.hidShiireName.value;
	parent.main.EigyoID.innerText=frmShiiresaki.hidEigyoName.value;
	
}
function asKigyoAction()
{
	if (frmKigyo.hidKigyoCD.value==""){
		parent.main.asOpenSearchWin(<%=CON_HONBU%>);
		return;}
	if (frmKigyo.hidTenpoCD.value=="0"){
		alert("店舗を選択してください");
		parent.main.asOpenSearchWin(<%=CON_HONBU%>);
		return;}
	parent.hed.document.frmSearch.hidComCD.value=frmKigyo.hidKigyoCD.value
	parent.hed.document.frmSearch.hidComName.value=frmKigyo.hidKigyoName.value
	parent.hed.document.frmSearch.hidBrcCD.value=frmKigyo.hidTenpoCD.value
	parent.hed.document.frmSearch.hidBrcName.value=frmKigyo.hidTenpoName.value
	parent.hed.document.frmSearch.hidMenuType.value=frmKigyo.hidTenpoKbn.value
	parent.hed.document.frmSearch.submit();
}
function asGyosyaAction()
{
	if (frmShiiresaki.hidShiireCD.value==""){
		parent.main.asOpenSearchWin(<%=CON_SIIRE%>);
		return;}
	parent.hed.document.frmSearch.hidComCD.value=frmShiiresaki.hidShiireCD.value
	parent.hed.document.frmSearch.hidComName.value=frmShiiresaki.hidShiireName.value
	parent.hed.document.frmSearch.hidBrcCD.value=frmShiiresaki.hidEigyoCD.value
	parent.hed.document.frmSearch.hidBrcName.value=frmShiiresaki.hidEigyoName.value
	parent.hed.document.frmSearch.hidMenuType.value=<%=CON_SIIRE%>
	parent.hed.document.frmSearch.submit();
}
//-->
</script>

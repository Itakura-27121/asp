<%

'************************************************************************
'*  ファイル名　  : javascript.asp
'*  版数　　　　　: 004
'*  機能概要　　　: Javascript
'*  備考　　　　　:
'*  更新履歴	  : 2001/09/11 Ver 001 初版  by 山村
'*  　　　　	  : 2009/04/06 Rev 9.4.6 メーカー対応  by 土井
'*  　　　　	  : 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************

'ASPITメニュー時のみ表示
if cstr(Session("WK_ComType"))=CON_ASPIT then
%>

<script language="JavaScript">
<!--

function asMasterInputChk(apintKbn,apstrAction)
{
//Edit Rev 9.4.6 by doi

//	if (apintKbn!=<%=CON_SIIRE%>){
//		if (frmKigyo.hidKigyoCD.value==""){
//			parent.main.asOpenSearchWin(<%=CON_HONBU%>);
//			return;}}
//	else{
//		if (frmShiiresaki.hidShiireCD.value==""){
//			parent.main.asOpenSearchWin(<%=CON_SIIRE%>);
//			return;}}
		
	if (apintKbn==<%=CON_SIIRE%>){
		if (frmShiiresaki.hidShiireCD.value==""){
			parent.main.asOpenSearchWin(<%=CON_SIIRE%>);
			return;}}
	else if (apintKbn==<%=CON_MAKERKBN%>){
		if (frmMaker.hidMakerCD.value==""){
			parent.main.asOpenSearchWin(<%=CON_MAKERKBN%>);
			return;}}
	else{
		if (frmKigyo.hidKigyoCD.value==""){
			parent.main.asOpenSearchWin(<%=CON_HONBU%>);
			return;}}

	frmMaster.action=apstrAction;
	frmMaster.submit();
}

function asOpenSearchWin(apintKbn,pTenSel)
{
	asWindowClose();
	
	var url
	var option
	var xHeight
	
	if (apintKbn==<%=CON_SIIRE%>){
		xHeight = '605,'}
	else if (apintKbn==<%=CON_MAKERKBN%>){
		xHeight = '550,'}
	else{
		xHeight = '630,'}	
		
	url = '../subwin/AspSelect/serch.asp?hidPhase=' + apintKbn + '&hidTenSel=' + pTenSel;

	option = 'width=500,height=' + xHeight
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
	parent.main.MakerID.innerText=frmMaker.hidMakerName.value;			//ADD Rev 9.4.6 by doi
	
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

//ADD Rev 9.4.6 メーカー対応 by doi
function asMakerAction()
{
	if (frmMaker.hidMakerCD.value==""){
		parent.main.asOpenSearchWin(<%=CON_MAKERKBN%>);
		return;}
	parent.hed.document.frmSearch.hidComCD.value=frmMaker.hidMakerCD.value
	parent.hed.document.frmSearch.hidComName.value=frmMaker.hidMakerName.value
	parent.hed.document.frmSearch.hidMenuType.value=<%=CON_MAKERKBN%>
	parent.hed.document.frmSearch.submit();
}
//-->
</script>

<%
end if
%>
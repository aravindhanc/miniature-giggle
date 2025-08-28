create procedure sp_TrialBalance
	@coy	char(3),
	@fyr	char(3),
	@pST	datetime,
	@pEN	datetime,
	@yST	datetime,
	@yEN	datetime	AS

/*
declare @coy	char(3)
declare @fyr	char(3)
declare	@pST	datetime
declare @pEN	datetime
declare @yST	datetime
declare @yEN	datetime

set @coy='APT'
set @fyr='F01'
set @pST='2001-06-01'
set @pEN='2001-06-30'
set @yST='2000-07-01'
set @yEN='2001-06-30'
*/

select	coycode,coyname,
	acctclass,acctclassname,
	'(' + rtrim(ltrim(dbo.udf_PadNumber(acctclass,2,'0'))) + ') ' + acctclassname as ClassFmt,
	acct,acctdesc,
	sum(pDR) as DRAmt,sum(pCR) as CRAmt,sum(pDR-pCR) as Bal,
	sum(yDR) as DRAmtYTD,sum(yCR) as CRAmtYTD,sum(yDR-yCR) as BalYTD
from	(
	select	c.coycode,c.coyname,
		a.acctclass,ac.AcctClassName,a.acct,a.acctdesc,
		pDR=case when t.JnlDate < @pST then 0 when t.JnlDate > @pEN then 0 else DRAmt end,
		pCR=case when t.JnlDate < @pST then 0 when t.JnlDate > @pEN then 0 else CRAmt end,
		yDR=case when t.JnlDate < @yST then 0 when t.JnlDate > @yEN then 0 else DRAmt end,
		yCR=case when t.JnlDate < @yST then 0 when t.JnlDate > @yEN then 0 else CRAmt end
	from	GLCoyCodes as c
		inner join ChartOfAccounts as a on c.CoyCode=a.CoyCode
		inner join AcctClassDesc as ac on a.AcctClass=ac.AcctClass
		inner join GLTransactions as t on 
			(c.CoyCode=t.CoyCode and a.Acct=t.Acct)
	where	c.coycode=@coy
		and	t.FinYR=@fyr
		and	((t.JnlDate between @pST and @pEN) or (t.JnlDate between @yST and @yEn))
	) as dt1
group by
	coycode,coyname,acctclass,acctclassname,acct,acctdesc
order by
	coycode,acctclass,acct
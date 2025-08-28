if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[usp_secGetUserPrivs]') and OBJECTPROPERTY(id, N'IsProcedure') = 1)
drop procedure [dbo].[usp_secGetUserPrivs]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[usp_secListObjByGroup]') and OBJECTPROPERTY(id, N'IsProcedure') = 1)
drop procedure [dbo].[usp_secListObjByGroup]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[usp_secLoadMenu]') and OBJECTPROPERTY(id, N'IsProcedure') = 1)
drop procedure [dbo].[usp_secLoadMenu]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[vw_secMenuList]') and OBJECTPROPERTY(id, N'IsView') = 1)
drop view [dbo].[vw_secMenuList]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[vw_secObjectView]') and OBJECTPROPERTY(id, N'IsView') = 1)
drop view [dbo].[vw_secObjectView]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[secGroupUsers]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[secGroupUsers]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[secGroups]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[secGroups]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[secMenuItems]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[secMenuItems]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[secObjects]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[secObjects]
GO

if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[secObjectsGroups]') and OBJECTPROPERTY(id, N'IsUserTable') = 1)
drop table [dbo].[secObjectsGroups]
GO

CREATE TABLE [dbo].[secGroupUsers] (
	[group_user__id] [int] NOT NULL ,
	[usr_id] [varchar] (50) COLLATE SQL_Latin1_General_CP1_CI_AS NULL ,
	[group_id] [int] NULL ,
	[read_access] [bit] NOT NULL ,
	[modify_access] [bit] NOT NULL ,
	[delete_access] [bit] NULL ,
	[disabled] [bit] NULL 
) ON [PRIMARY]
GO

CREATE TABLE [dbo].[secGroups] (
	[group_id] [int] IDENTITY (1, 1) NOT NULL ,
	[group_name] [nvarchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[group_admin] [bit] NOT NULL ,
	[disabled] [bit] NULL 
) ON [PRIMARY]
GO

CREATE TABLE [dbo].[secMenuItems] (
	[m_id] [int] IDENTITY (1, 1) NOT NULL ,
	[menu_def_id] [int] NULL ,
	[m_key] [char] (20) COLLATE Latin1_General_CI_AS NULL ,
	[m_parent] [char] (20) COLLATE Latin1_General_CI_AS NULL ,
	[m_text] [char] (100) COLLATE Latin1_General_CI_AS NULL ,
	[m_edittext] [char] (100) COLLATE Latin1_General_CI_AS NULL ,
	[m_image] [smallint] NULL ,
	[m_selectedimage] [smallint] NULL ,
	[m_type] [char] (1) COLLATE Latin1_General_CI_AS NULL ,
	[obj_id] [int] NULL ,
	[m_node_seq] [int] NULL 
) ON [PRIMARY]
GO

CREATE TABLE [dbo].[secObjects] (
	[obj_id] [int] IDENTITY (1, 1) NOT NULL ,
	[obj_type] [int] NULL ,
	[obj_name] [nvarchar] (128) COLLATE Latin1_General_CI_AS NULL ,
	[obj_depends_id] [int] NULL ,
	[obj_default_desc] [varchar] (50) COLLATE Latin1_General_CI_AS NULL ,
	[obj_comment] [nvarchar] (250) COLLATE Latin1_General_CI_AS NULL ,
	[obj_image] [smallint] NULL ,
	[obj_selectedimage] [smallint] NULL ,
	[disabled] [bit] NULL 
) ON [PRIMARY]
GO

CREATE TABLE [dbo].[secObjectsGroups] (
	[obj_id] [int] NOT NULL ,
	[group_id] [int] NOT NULL ,
	[disabled] [bit] NULL 
) ON [PRIMARY]
GO

ALTER TABLE [dbo].[secGroups] WITH NOCHECK ADD 
	CONSTRAINT [PK_secGroups] PRIMARY KEY  CLUSTERED 
	(
		[group_id]
	)  ON [PRIMARY] 
GO

ALTER TABLE [dbo].[secObjects] WITH NOCHECK ADD 
	CONSTRAINT [PK_secObjects] PRIMARY KEY  CLUSTERED 
	(
		[obj_id]
	) WITH  FILLFACTOR = 99  ON [PRIMARY] 
GO

 CREATE  CLUSTERED  INDEX [IX_secGroupUsers_usr_id] ON [dbo].[secGroupUsers]([usr_id]) WITH  FILLFACTOR = 99 ON [PRIMARY]
GO

 CREATE  CLUSTERED  INDEX [IX_secMenuItems_menu_def_id] ON [dbo].[secMenuItems]([menu_def_id]) ON [PRIMARY]
GO

 CREATE  CLUSTERED  INDEX [IX_secObjectsGroups_obj_id] ON [dbo].[secObjectsGroups]([obj_id]) WITH  FILLFACTOR = 99 ON [PRIMARY]
GO

ALTER TABLE [dbo].[secGroupUsers] ADD 
	CONSTRAINT [DF_secGroupUsers_diabled] DEFAULT (0) FOR [disabled],
	CONSTRAINT [PK_secGroupUsers] PRIMARY KEY  NONCLUSTERED 
	(
		[group_user__id]
	)  ON [PRIMARY] 
GO

 CREATE  INDEX [IX_secGroupUsers_group_id] ON [dbo].[secGroupUsers]([group_id]) ON [PRIMARY]
GO

ALTER TABLE [dbo].[secGroups] ADD 
	CONSTRAINT [DF_secGroupNames_group_admin] DEFAULT (0) FOR [group_admin],
	CONSTRAINT [DF_secGroupNames_disabled] DEFAULT (0) FOR [disabled]
GO

ALTER TABLE [dbo].[secMenuItems] ADD 
	CONSTRAINT [PK_secMenuItems] PRIMARY KEY  NONCLUSTERED 
	(
		[m_id]
	)  ON [PRIMARY] 
GO

 CREATE  INDEX [IX_secMenuItems_obj_id] ON [dbo].[secMenuItems]([obj_id]) WITH  FILLFACTOR = 99 ON [PRIMARY]
GO

ALTER TABLE [dbo].[secObjects] ADD 
	CONSTRAINT [DF_secObjects_obj_depends_id] DEFAULT (0) FOR [obj_depends_id],
	CONSTRAINT [DF_secObjects_disabled] DEFAULT (0) FOR [disabled]
GO

 CREATE  INDEX [IX_secObjects_obj_type] ON [dbo].[secObjects]([obj_type]) WITH  FILLFACTOR = 99 ON [PRIMARY]
GO

 CREATE  INDEX [IX_secObjects_obj_name] ON [dbo].[secObjects]([obj_name]) WITH  FILLFACTOR = 99 ON [PRIMARY]
GO

 CREATE  INDEX [IX_secObjects_obj_altkey] ON [dbo].[secObjects]([obj_type], [obj_name]) WITH  FILLFACTOR = 99 ON [PRIMARY]
GO

 CREATE  INDEX [IX_secObjects_obj_depends_id] ON [dbo].[secObjects]([obj_depends_id]) ON [PRIMARY]
GO

ALTER TABLE [dbo].[secObjectsGroups] ADD 
	CONSTRAINT [DF_secObjectsGroups_disabled] DEFAULT (0) FOR [disabled],
	CONSTRAINT [PK_secObjectsGroups] PRIMARY KEY  NONCLUSTERED 
	(
		[obj_id],
		[group_id]
	)  ON [PRIMARY] 
GO

 CREATE  INDEX [IX_secObjectsGroups_group_id] ON [dbo].[secObjectsGroups]([group_id]) WITH  FILLFACTOR = 99 ON [PRIMARY]
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE view [dbo].vw_secMenuList
as

select
	mi.menu_def_id,
	mi.m_key,
	mi.m_parent,
	mi.m_text,
	mi.m_edittext,
	mi.m_image,
	mi.m_selectedimage,
	mi.obj_id,
	mi.m_id,
	mi.m_node_seq,
	so.obj_type,
	so.obj_name,
	isnull(so.disabled,0) as MenuDisabled
from	secMenuItems as mi
	left join secObjects as so on mi.obj_id=so.obj_id


GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE view [dbo].vw_secObjectView
as
select
	so.obj_id,
	so.obj_type,
	dbo.udf_secObjectType(so.obj_type) as ObjectType,
	so.obj_name,
	so.obj_default_desc,
	so.obj_comment,
	so.disabled,
	so.obj_depends_id,
	isnull(sd.obj_type,0) as dep_obj_type,
	dbo.udf_secObjectType(isnull(sd.obj_type,0)) as dep_ObjectType,
	isnull(sd.obj_name,'') as dep_obj_name,
	isnull(sd.obj_default_desc,'') as dep_obj_default_desc,
	isnull(sd.obj_comment,'') as dep_obj_comment,
	isnull(sd.disabled,0) as dep_disabled
from 	secobjects as so
	left join secobjects as sd on so.obj_depends_id=sd.obj_id

GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE procedure usp_secGetUserPrivs
@usrID varchar(50)

as
/*
declare @usrID varchar(50)
set @usrID='R.M.Bryant'
*/
select	s.*,
	u.usr_id,usr_name,usr_group,usr_e_mail,last_name,first_name,
	company_code,office_id,department_id,
	group_id,read_access,modify_access,delete_access,
	secure_code, disabled 
from	users as u
	inner join secGroupUsers as s on u.usr_id=s.usr_id
where	u.usr_id=@usrID


GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

create procedure usp_secListObjByGroup
@groupID int as

select
	sg.group_id,
	so.obj_id,
	so.obj_type,
	dbo.udf_secObjectType(so.obj_type) as ObjectType,
	so.obj_name,
	so.obj_default_desc

from 	secobjects as so
	left join secobjectsgroups as sg on so.obj_id=sg.obj_id
where	sg.group_id=@groupID or sg.group_id is null


GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO

SET QUOTED_IDENTIFIER ON 
GO
SET ANSI_NULLS ON 
GO

CREATE procedure usp_secLoadMenu
	@usrID	varchar(50),
	@defID	int=null
as

/*
declare @usrID		varchar(50)
declare @defID		int = null
set @usrID='R.M.Bryant'


*/

set @defID=isnull(@defID,-1)

/* Get the admin privilege */
declare @admin		int
set @admin=isnull((	select admin=case secure_code
				when 'ISYS' then 1
				else 0 end
		from	users
		where	usr_id=@usrID),0)
/* =============================================================== */
/* Return everything for admin privilege */

--set @admin=0
if @admin=1
begin
	select
		mi.menu_def_id,
		mi.m_key,
		mi.m_parent,
		so.obj_default_desc as m_text,
		mi.m_edittext,
		mi.m_image,
		mi.m_selectedimage,
		mi.obj_id,
		mi.m_id,
		mi.m_node_seq,
		so.obj_type,
		so.obj_name,
		1 as read_access, 1 as modify_access, 1 as delete_access
	from	secMenuItems as mi
		inner join secObjects as so on mi.obj_id=so.obj_id
	where	(@defID =-1 or (@defID=mi.menu_def_id))
	order by
		menu_def_id,
		m_node_seq
end

/* Only allow what we can see */
if @admin=0
begin

select
	mi.menu_def_id,
	mi.m_key,
	mi.m_parent,
	so.obj_default_desc as m_text,
	mi.m_edittext,
	mi.m_image,
	mi.m_selectedimage,
	mi.obj_id,
	mi.m_id,
	mi.m_node_seq,
	so.obj_type,
	so.obj_name,
	so.read_access,so.modify_access,so.delete_access
from	secMenuItems as mi
	inner join (
/* This section get a list of all objects the user can access */
			select
				so.obj_id,
				so.obj_type,
				so.obj_name,
				so.obj_default_desc,
				max(up.read_access) as read_access,
				max(up.modify_access) as modify_access,
				max(up.delete_access) as delete_access
			from	secObjects as so
				inner join secObjectsGroups as sog on so.obj_id=so.obj_id
				inner join (	select	su.usr_id,
							su.group_id,
							cast(su.read_access as int) as read_access,
							cast(su.modify_access as int) as modify_access,
							cast(su.delete_access as int) as delete_access
						from	secGroupUsers as su
							inner join users as u on su.usr_id=u.usr_id
						where	su.usr_id=@usrID and su.disabled=0) as up
					on sog.group_id=up.group_id
			where	so.disabled=0
			group by
				so.obj_id,
				so.obj_type,
				so.obj_name,
				so.obj_default_desc) as so
/* End of all objects the user can access */
		on mi.obj_id=so.obj_id
where	(@defID =-1 or (@defID=mi.menu_def_id))
order by
	menu_def_id,
	m_node_seq
end
GO
SET QUOTED_IDENTIFIER OFF 
GO
SET ANSI_NULLS ON 
GO


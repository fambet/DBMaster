CREATE TABLE [NumGarePerMedia] (
  [IdLocalità] LONG,
  [CodSocietà] VARCHAR (16),
  [GareDisputate] LONG,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdLocalità], [CodSocietà])
)

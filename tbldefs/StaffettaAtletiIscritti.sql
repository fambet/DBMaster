CREATE TABLE [StaffettaAtletiIscritti] (
  [IdgaraLocalità] LONG CONSTRAINT [GareLocalitàStaffettaAtletiIscritti] REFERENCES [GareLocalità] ([IdGaraLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [CodiceAtleta] VARCHAR (20),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdgaraLocalità], [CodiceAtleta])
)

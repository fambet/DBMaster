CREATE TABLE [DescPassaggiAustraliana] (
  [IDDescPassaggiAustraliana] AUTOINCREMENT,
  [IdGaraLocalità] LONG CONSTRAINT [GareLocalitàDescPassaggiAustraliana] REFERENCES [GareLocalità] ([IdGaraLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [NumPassaggio] SHORT,
  [DescPassaggio] VARCHAR (10),
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([IdGaraLocalità], [NumPassaggio])
)

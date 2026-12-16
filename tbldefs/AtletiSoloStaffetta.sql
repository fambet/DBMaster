CREATE TABLE [AtletiSoloStaffetta] (
  [IdLocalità] LONG CONSTRAINT [LocalitàAtletiSoloStaffetta] REFERENCES [Località] ([Idlocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [CodiceAtleta] VARCHAR (16) CONSTRAINT [MeetingAtletiAtletiSoloStaffetta] REFERENCES [MeetingAtleti] ([CodiceAtleta]) ON UPDATE CASCADE  ON DELETE CASCADE ,
   CONSTRAINT [IdLocalitàCodiceAtleta] PRIMARY KEY ([IdLocalità], [CodiceAtleta])
)

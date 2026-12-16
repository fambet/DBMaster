CREATE TABLE [MeetingIscritti] (
  [CodiceAtleta] VARCHAR (16) CONSTRAINT [MeetingAtletiMeetingIscritti] REFERENCES [MeetingAtleti] ([CodiceAtleta]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [IdLocalità] LONG CONSTRAINT [{9984C307-AF27-45FF-8B31-CB7B5F9C5192}] REFERENCES [Località] ([IdLocalità]) ON UPDATE CASCADE  ON DELETE CASCADE ,
  [FuoriGara] BIT,
  [Assente] BIT,
  [RecordCartellino] SHORT,
  [OnLine] BIT,
   CONSTRAINT [PrimaryKey] PRIMARY KEY ([CodiceAtleta], [IdLocalità])
)

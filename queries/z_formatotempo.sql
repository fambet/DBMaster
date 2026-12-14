SELECT
  MeetingIscrizioni.TempoGara,
  Format(
    Int([TempoGara] / 60),
    "00"
  )& " " & Int(
    modvba([TempoGara], 60)
  )& " " & Format(
    IIf(
      Len(
        IIf(
          InStr(
            CStr([tempogara]),
            ","
          ) > 0,
          Mid(
            CStr([tempogara]),
            InStr(
              CStr([tempogara]),
              ","
            ) + 1
          ),
          0
        )
      ) = 1,
      CInt(
        IIf(
          InStr(
            CStr([tempogara]),
            ","
          ) > 0,
          Mid(
            CStr([tempogara]),
            InStr(
              CStr([tempogara]),
              ","
            ) + 1
          ),
          0
        )
      ) * 10,
      CInt(
        IIf(
          InStr(
            CStr([tempogara]),
            ","
          ) > 0,
          Mid(
            CStr([tempogara]),
            InStr(
              CStr([tempogara]),
              ","
            ) + 1
          ),
          0
        )
      )
    ),
    "00"
  ) AS Espr1,
  Format(
    Int([TempoGara] / 60),
    "00"
  ) AS MinG,
  Int(
    modvba([TempoGara], 60)
  ) AS SecG,
  Format(
    IIf(
      Len(
        IIf(
          InStr(
            CStr([tempogara]),
            ","
          ) > 0,
          Mid(
            CStr([tempogara]),
            InStr(
              CStr([tempogara]),
              ","
            ) + 1
          ),
          0
        )
      ) = 1,
      CInt(
        IIf(
          InStr(
            CStr([tempogara]),
            ","
          ) > 0,
          Mid(
            CStr([tempogara]),
            InStr(
              CStr([tempogara]),
              ","
            ) + 1
          ),
          0
        )
      ) * 10,
      CInt(
        IIf(
          InStr(
            CStr([tempogara]),
            ","
          ) > 0,
          Mid(
            CStr([tempogara]),
            InStr(
              CStr([tempogara]),
              ","
            ) + 1
          ),
          0
        )
      )
    ),
    "00"
  ) AS CentG
FROM
  MeetingIscrizioni
WHERE
  (
    (
      (MeetingIscrizioni.TempoGara) > 0
    )
  );

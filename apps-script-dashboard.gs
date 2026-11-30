function getDashboardSummary() {
  const snapshot = getDashboardSnapshot_();

  return {
    ok: true,
    data: snapshot.summary
  };
}

function getAbsentByUtusan(utusan, dashboardPin) {
  const configuredPin =
    PropertiesService.getScriptProperties().getProperty('DASHBOARD_PIN') || '';

  if (configuredPin.length < 12) {
    return {
      ok: false,
      message: 'Atur Script Property DASHBOARD_PIN minimal 12 karakter.'
    };
  }

  if (String(dashboardPin || '') !== configuredPin) {
    return {
      ok: false,
      message: 'PIN panitia salah.'
    };
  }

  const requestedUtusan = String(utusan || '').trim();

  if (!requestedUtusan) {
    return {
      ok: false,
      message: 'Nama PJ kosong.'
    };
  }

  const snapshot = getDashboardSnapshot_();
  const absentees = snapshot.people
    .filter(person =>
      person.utusan === requestedUtusan &&
      !snapshot.acceptedGuestIds.has(person.guest_id)
    )
    .map(person => ({
      nama: person.nama
    }));

  return {
    ok: true,
    data: {
      utusan: requestedUtusan,
      absentees: absentees
    }
  };
}

function getDashboardSnapshot_() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const rosterSheet = spreadsheet.getSheetByName(SHEET_DATA);
  const attendanceSheet = spreadsheet.getSheetByName(SHEET_ATTENDANCE);

  if (!rosterSheet) {
    throw new Error(`Sheet "${SHEET_DATA}" tidak ditemukan.`);
  }

  if (!attendanceSheet) {
    throw new Error(`Sheet "${SHEET_ATTENDANCE}" tidak ditemukan.`);
  }

  const rosterValues = rosterSheet.getDataRange().getValues();
  const attendanceValues = attendanceSheet.getDataRange().getValues();

  if (!rosterValues.length || !attendanceValues.length) {
    throw new Error('Header sheet peserta atau kehadiran belum tersedia.');
  }

  const rosterIndex = getHeaderMap(rosterValues[0]);
  const attendanceIndex = getHeaderMap(attendanceValues[0]);

  requireDashboardColumns_(
    rosterIndex,
    ['guest_id', 'nama', 'utusan'],
    SHEET_DATA
  );
  requireDashboardColumns_(
    attendanceIndex,
    ['guest_id', 'status'],
    SHEET_ATTENDANCE
  );

  const peopleById = new Map();

  rosterValues.slice(1).forEach(row => {
    const guestId = String(row[rosterIndex.guest_id] || '').trim();

    if (!guestId || peopleById.has(guestId)) {
      return;
    }

    peopleById.set(guestId, {
      guest_id: guestId,
      nama: String(row[rosterIndex.nama] || '').trim() || guestId,
      utusan:
        String(row[rosterIndex.utusan] || '').trim() ||
        'Belum ditentukan'
    });
  });

  const acceptedGuestIds = new Set();

  attendanceValues.slice(1).forEach(row => {
    const guestId = String(row[attendanceIndex.guest_id] || '').trim();
    const status = String(row[attendanceIndex.status] || '')
      .trim()
      .toLowerCase();

    if (guestId && status === 'accepted') {
      acceptedGuestIds.add(guestId);
    }
  });

  const people = Array.from(peopleById.values());
  const groups = new Map();
  let present = 0;

  people.forEach(person => {
    let group = groups.get(person.utusan);

    if (!group) {
      group = {
        utusan: person.utusan,
        total: 0,
        present: 0,
        absent: 0
      };
      groups.set(person.utusan, group);
    }

    group.total++;

    if (acceptedGuestIds.has(person.guest_id)) {
      group.present++;
      present++;
    } else {
      group.absent++;
    }
  });

  const total = people.length;
  const byUtusan = Array.from(groups.values()).sort((left, right) =>
    left.utusan.localeCompare(right.utusan, 'id')
  );

  return {
    people: people,
    acceptedGuestIds: acceptedGuestIds,
    summary: {
      total: total,
      present: present,
      absent: total - present,
      byUtusan: byUtusan
    }
  };
}

function requireDashboardColumns_(headerMap, requiredColumns, sheetName) {
  const missingColumn = requiredColumns.find(
    column => headerMap[column] === undefined
  );

  if (missingColumn) {
    throw new Error(
      `Kolom "${missingColumn}" belum ada di sheet "${sheetName}".`
    );
  }
}

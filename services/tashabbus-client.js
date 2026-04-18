const BASE_URL = "https://api.5tashabbus.uz";

async function getAthleteInfo({ documentSeries, documentNumber, dateOfBirth, identityDocumentId = 2, lang = "uz_latn", initiativTypeId = 1 }) {
  const params = new URLSearchParams({
    DocumentSeries: documentSeries,
    DocumentNumber: documentNumber,
    DateOfBirth: dateOfBirth,
    identityDocumentId: String(identityDocumentId),
    lang,
    initiativTypeId: String(initiativTypeId),
  });

  const url = `${BASE_URL}/Account/GetAthleteInfoForRegistration?${params.toString()}`;

  const response = await fetch(url, {
    method: "POST",
    headers: {
      "accept": "application/json, text/plain, */*",
      "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
      "authorization": "Bearer null",
      "content-type": "application/x-www-form-urlencoded",
      "priority": "u=1, i",
      "sec-ch-ua": "\"Chromium\";v=\"146\", \"Not-A.Brand\";v=\"24\", \"Google Chrome\";v=\"146\"",
      "sec-ch-ua-mobile": "?0",
      "sec-ch-ua-platform": "\"Linux\"",
      "sec-fetch-dest": "empty",
      "sec-fetch-mode": "cors",
      "sec-fetch-site": "same-site",
      "x-user-type-id": "1",
    },
    referrer: "https://5tashabbus.uz/",
    body: null,
    mode: "cors",
    credentials: "include"
  });

  const text = await response.text();
  let data = null;

  try {
    data = text ? JSON.parse(text) : null;
  } catch {
    data = text;
  }

  if (!response.ok) {
    throw new Error(data?.message || `HTTP ${response.status}`);
  }

  return data;
}

async function getRegions() {
  const response = await fetch(`${BASE_URL}/SpRegion/GetSpRegionItems`, {
    method: "POST",
    headers: {
      "accept": "application/json, text/plain, */*",
      "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
      "authorization": "Bearer null",
      "content-type": "application/x-www-form-urlencoded",
      "sec-fetch-dest": "empty",
      "sec-fetch-mode": "cors",
      "sec-fetch-site": "same-site",
      "x-user-type-id": "1",
    },
    referrer: "https://5tashabbus.uz/",
    credentials: "include"
  });

  const data = await response.json();
  if (data?.items) {
    return data.items;
  }
  return data || [];
}

async function getDistricts(regionId) {
  const params = new URLSearchParams({ id: String(regionId) });
  const response = await fetch(`${BASE_URL}/SpDistrict/GetSpDistrictItemsByRegionId?${params.toString()}`, {
    method: "POST",
    headers: {
      "accept": "application/json, text/plain, */*",
      "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
      "authorization": "Bearer null",
      "content-type": "application/x-www-form-urlencoded",
      "sec-fetch-dest": "empty",
      "sec-fetch-mode": "cors",
      "sec-fetch-site": "same-site",
      "x-user-type-id": "1",
    },
    referrer: "https://5tashabbus.uz/",
    credentials: "include"
  });

  const data = await response.json();
  if (data?.items) {
    return data.items;
  }
  return data || [];
}

async function getMfy(districtId) {
  const params = new URLSearchParams({ id: String(districtId) });
  const response = await fetch(`${BASE_URL}/SpMfy/GetSpMfyItemsByDistrictId?${params.toString()}`, {
    method: "POST",
    headers: {
      "accept": "application/json, text/plain, */*",
      "accept-language": "en,en-US;q=0.9,ru;q=0.8,uz;q=0.7",
      "authorization": "Bearer null",
      "content-type": "application/x-www-form-urlencoded",
      "sec-fetch-dest": "empty",
      "sec-fetch-mode": "cors",
      "sec-fetch-site": "same-site",
      "x-user-type-id": "1",
    },
    referrer: "https://5tashabbus.uz/",
    credentials: "include"
  });

  const data = await response.json();
  if (data?.items) {
    return data.items;
  }
  return data || [];
}

module.exports = {
  getAthleteInfo,
  getRegions,
  getDistricts,
  getMfy,
};

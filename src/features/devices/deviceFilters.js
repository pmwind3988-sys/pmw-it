import { statusOf, inFleet, RETIRED } from './lifecycle/status.js';
import { cleanLocation } from './map/locations.js';
import { needsWork, securityRiskOf } from './health.js';
import { numberKey } from './employee/employeeDirectory.js';
import { hasSoftware, isOldScan, scanKindOf } from './fleetFacts.js';

const STALE_MS = 180 * 86_400_000;

export const IN_FLEET = 'In fleet';

/** In use, in repair or in the IT Stash: everything still held, retired machines aside. */
export const NOT_RETIRED = 'Not retired';

/**
 * The status the List uses when nobody has chosen one. Rental only counts the
 * IT Stash too: a rented machine is paid for whether or not anybody has it.
 */
export const defaultStatusOf = (filters) => (filters.rental === 'yes' ? NOT_RETIRED : IN_FLEET);

export function ramBucket(installedRamGB) {
  return typeof installedRamGB === 'number' ? `${installedRamGB} GB` : 'Unknown';
}

export const isStale = (device, now = Date.now()) =>
  typeof device.scannedOn === 'number' && now - device.scannedOn > STALE_MS;

/**
 * The one place a missing value gets a name. The charts count by this and the
 * matchers compare against it, so clicking a bar labelled "Unassigned" finds
 * the very rows that were counted into it. A blank string counts as missing:
 * SharePoint hands back "" for a column nobody filled in.
 */
export const UNASSIGNED = 'Unassigned';

export const labelOf = (value) =>
  (value === null || value === undefined || value === '' ? UNASSIGNED : String(value));

/** The risk bands the dashboard's "Need attention" figure is counted from. */
export const ATTENTION_LEVELS = ['Critical', 'High'];

const MATCHERS = {
  // A stored level (Critical, High, Watch, OK -- old links carry these) or the
  // band a person reads (High, Medium, Low).
  risk: (device, value) => device.riskLevel === value || securityRiskOf(device.riskLevel) === value,
  attention: (device) => ATTENTION_LEVELS.includes(device.riskLevel),
  type: (device, value) => labelOf(device.deviceType) === value,
  department: (device, value) => labelOf(device.department) === value,
  storage: (device, value) => labelOf(device.storageType) === value,
  ram: (device, value) => ramBucket(device.installedRamGB) === value,
  cpu: (device, value) => labelOf(device.cpuAgeBand) === value,
  windows: (device, value) => labelOf(device.windowsVersion) === value,
  os: (device, value) =>
    (value === 'Unsupported' ? device.osSupported === false : device.osSupported === true),
  // Mirrors the dashboard figure exactly: an antivirus state the scan could not
  // read is unknown, not unprotected, and must not land in either bucket.
  av: (device, value) =>
    (value === 'Unprotected' ? device.avProtected === false : device.avProtected === true),
  part: (device, value) => {
    const [key, grade] = String(value).split(':');
    return device.parts?.[key]?.grade === grade;
  },
  critical: (device) => (device.criticalParts?.length ?? 0) > 0,
  // Critical or Needs attention on any part -- the map's "need work" figure.
  work: (device) => needsWork(device),
  persona: (device, value) => labelOf(device.personaLabel) === value,
  license: (device, value) => labelOf(device.licenseStatus) === value,
  // Two different questions, one key: 'Dependent' is everyone whose work lives
  // on the server, 'Bottleneck' is the subset reaching it over Wi-Fi.
  server: (device, value) => (value === 'Bottleneck'
    ? device.serverDependent === true && device.networkRisk === 'Severe'
    : device.serverDependent === true),
  formfit: (device) => device.formFactorMatches === false,
  stale: (device) => isStale(device),
  status: (device, value) => {
    if (value === IN_FLEET) return inFleet(device);
    if (value === NOT_RETIRED) return statusOf(device) !== RETIRED;
    return statusOf(device) === value;
  },
  location: (device, value) => labelOf(cleanLocation(device.location)) === value,
  // Licence facts. An old scan never said whether Windows is activated or the
  // machine joined, so it matches neither "Not activated" nor "Not joined".
  winlicence: (device, value) => labelOf(device.windowsLicenseType) === value,
  winact: (device, value) => !isOldScan(device) && labelOf(device.windowsActivation) === value,
  officelic: (device, value) => labelOf(device.officeLicenseType) === value,
  officewarn: (device) => device.officePersonal === true,
  joined: (device, value) => !isOldScan(device) && labelOf(device.deviceJoin) === value,
  software: (device, value) => hasSoftware(device, value),
  scan: (device, value) => scanKindOf(device.scanVersion) === value,
  warranty: (device, value) => device.warrantyStatus === value,
  employee: (device, value) => device.employeeStatus === value,
  rentalOrder: (device, value) => String(device.rentalOrder ?? '').trim() === value,
  rental: (device, value) => (value === 'no' ? device.rental !== true : device.rental === true),
  q: (device, value) => {
    const needle = value.toLowerCase();
    // Typed with or without its space: `PC 069`, `pc069`.
    const number = numberKey(value);
    if (number && numberKey(device.employeeNo).includes(number)) return true;
    return `${device.computerName ?? ''} ${(device.previousNames ?? []).join(' ')} ${device.owner ?? ''} ${device.detectedEmail ?? ''} ${device.serialNumber ?? ''} ${device.anydeskId ?? ''} ${device.rentalOrder ?? ''} ${device.rentalCompany ?? ''}`
      .toLowerCase().includes(needle);
  },
};

export function applyFilters(devices, params) {
  return devices.filter((device) =>
    Object.entries(params).every(([key, value]) => {
      if (!value) return true;
      const matcher = MATCHERS[key];
      return matcher ? matcher(device, value) : true;
    }));
}

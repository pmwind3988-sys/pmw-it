import { EMPLOYEE_STATUS } from '../employee/employeeDirectory';

/** The number, with HR's name for it, or why there is none. */
export default function EmployeeCell({ device }) {
  if (device.employeeNo) {
    return (
      <span className="ec">
        <span className="ec-no">{device.employeeNo}</span>
        {device.hrName && <span className="ec-sub">{device.hrName}{device.hrInactive ? ' · inactive in HR' : ''}</span>}
      </span>
    );
  }
  const quiet = device.employeeStatus === EMPLOYEE_STATUS.noEmail || device.employeeStatus === EMPLOYEE_STATUS.unread;
  return quiet ? '—' : <span className="ec-sub">{device.employeeStatus}</span>;
}

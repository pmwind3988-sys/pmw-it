/** A file SharePoint will not save over while somebody has it open (HTTP 423). */
export class LockedError extends Error {
  constructor(message = 'The file is open in Excel') {
    super(message);
    this.name = 'LockedError';
  }
}

/** A write refused because the row changed since it was read (HTTP 412). */
export class ConflictError extends Error {
  constructor(message = 'The link changed while it was being submitted') {
    super(message);
    this.name = 'ConflictError';
  }
}

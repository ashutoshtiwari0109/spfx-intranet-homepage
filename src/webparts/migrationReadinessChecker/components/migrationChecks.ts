export type Severity = 'blocker' | 'warning';

export interface IIssue {
  severity: Severity;
  message: string;
  fix: string;
}

export interface IFileInfo {
  name: string;
  path: string;
  sizeBytes: number;
}

const GB = 1024 * 1024 * 1024;

export const PATH_LIMIT = 400;
export const HARD_SIZE_LIMIT_GB = 250;
export const DEFAULT_POLICY_LIMIT_GB = 15;
export const INVALID_NAME_CHARS = ['~', '"', '#', '%', '&', '*', ':', '<', '>', '?', '/', '\\', '{', '|', '}'];
export const BLOCKED_EXTENSIONS = ['.exe', '.bat', '.cmd', '.dll', '.vbs', '.msi'];

export function formatSize(bytes: number): string {
  if (bytes >= GB) return `${(bytes / GB).toFixed(1)} GB`;
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  if (bytes >= 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${bytes} B`;
}

export function checkFile(file: IFileInfo, policyLimitGb: number): IIssue[] {
  const issues: IIssue[] = [];

  if (file.path.length > PATH_LIMIT) {
    issues.push({
      severity: 'warning',
      message: `Path is ${file.path.length} characters (limit ${PATH_LIMIT})`,
      fix: 'Shorten the file or folder names, or move the file closer to the library root.'
    });
  }

  const badChars = INVALID_NAME_CHARS.filter((c) => file.name.indexOf(c) !== -1);
  if (badChars.length > 0) {
    issues.push({
      severity: 'warning',
      message: `Invalid characters in name: ${badChars.join(' ')}`,
      fix: `Remove or replace ${badChars.join(' ')} in the file name.`
    });
  }

  if (/^[\s.]|[\s.]$/.test(file.name)) {
    issues.push({
      severity: 'warning',
      message: 'File name starts or ends with a space or period',
      fix: 'Trim spaces and periods from the start and end of the file name.'
    });
  }

  const hardLimitBytes = HARD_SIZE_LIMIT_GB * GB;
  const policyLimitBytes = policyLimitGb * GB;
  if (file.sizeBytes > hardLimitBytes) {
    issues.push({
      severity: 'blocker',
      message: `File is ${formatSize(file.sizeBytes)} (SharePoint limit ${HARD_SIZE_LIMIT_GB} GB)`,
      fix: 'Split or compress the file, or store it outside SharePoint.'
    });
  } else if (file.sizeBytes > policyLimitBytes) {
    issues.push({
      severity: 'warning',
      message: `File is ${formatSize(file.sizeBytes)} (policy limit ${policyLimitGb} GB)`,
      fix: 'Review with the file owner: archive, compress, or approve an exception.'
    });
  }

  const dot = file.name.lastIndexOf('.');
  const extension = dot >= 0 ? file.name.substring(dot).toLowerCase() : '';
  if (BLOCKED_EXTENSIONS.indexOf(extension) !== -1) {
    issues.push({
      severity: 'blocker',
      message: `Blocked file type (${extension})`,
      fix: 'Remove the file from the library or archive it outside SharePoint.'
    });
  }

  return issues;
}

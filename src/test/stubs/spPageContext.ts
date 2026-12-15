/** Stand-in voor @microsoft/sp-page-context in Jest: alleen de permissies die Liber gebruikt. */
export class SPPermission {
  public static readonly editListItems: SPPermission = new SPPermission('editListItems');
  public static readonly manageSubwebs: SPPermission = new SPPermission('manageSubwebs');
  public static readonly manageWeb: SPPermission = new SPPermission('manageWeb');
  public constructor(public readonly name: string) {}
}

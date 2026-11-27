/**
 * SharePoint List LiveData provider: DISABLED placeholder.
 *
 * Microsoft documents LiveData for SharePoint Lists, but the authoring/runtime contract is not documented and has not
 * been observed in a tenant. Studio therefore does not export any list binding: this provider reports
 * `unsupported`, validates nothing as exportable and compiles nothing. Do not generalize the Excel manifest contract
 * (docs/research/live-excel-contract-observed.md) to lists without evidence; see docs/research/sharepoint-list-livedata.md.
 */
export const SHAREPOINT_LIST_LIVE_PROVIDER = {
  id: 'sharepoint-list-livedata',
  capability: 'unsupported' as const,
  enabled: false as const,
  reason: 'The SharePoint List LiveData contract has not been observed. Research requires separate tenant approval.',
  /** Always refuses: no list binding may be exported. */
  compile(): never {
    throw new Error('SharePoint List LiveData export is not implemented.');
  },
};

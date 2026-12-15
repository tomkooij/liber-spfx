/**
 * Stand-in voor @microsoft/sp-http in Jest. Het echte pakket laadt interne SharePoint-modules
 * die buiten SharePoint niet bestaan. De webonderdelen gebruiken alleen SPHttpClient.configurations.v1.
 */
export const SPHttpClient = {
  configurations: { v1: { flags: 'v1' } }
};
export type SPHttpClientResponse = Response;

/** Draait voor elk testbestand (config/jest.config.json, setupFilesAfterEnv). */
import { clearLiberCache } from '../common/liberApi';

// De webonderdelen bewaren lijsten in localStorage en delen lopende verzoeken (withCache/shared in liberApi).
// Zonder opruimen ziet een test de cache, of een nog lopend verzoek, van de vorige.
beforeEach(() => {
  clearLiberCache();
  window.localStorage.clear();
});

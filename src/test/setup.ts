/** Draait voor elke testbestand (config/jest.config.json, setupFilesAfterEnv). */

// De webonderdelen bewaren lijsten in localStorage (withCache in liberApi). jsdom houdt die vast
// tussen tests; zonder opruimen ziet een test de cache van de vorige.
beforeEach(() => {
  window.localStorage.clear();
});

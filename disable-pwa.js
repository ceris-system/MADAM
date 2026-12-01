async function removeLegacyAppWorker() {
  if (!("serviceWorker" in navigator)) return;

  const legacyWorkerUrl = new URL("./service-worker.js", window.location.href).href;
  try {
    const registrations = await navigator.serviceWorker.getRegistrations();
    const legacyRegistrations = registrations.filter((registration) =>
      [registration.active, registration.waiting, registration.installing]
        .some((worker) => worker?.scriptURL === legacyWorkerUrl)
    );
    await Promise.all(legacyRegistrations.map((registration) => registration.unregister()));

    if ("caches" in window) {
      const cacheNames = await window.caches.keys();
      await Promise.all(
        cacheNames
          .filter((name) => name.startsWith("mama-sita-dashboard-"))
          .map((name) => window.caches.delete(name))
      );
    }
  } catch (error) {
    console.error("Could not remove previous offline app support:", error);
  }
}

removeLegacyAppWorker();

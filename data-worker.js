// data-worker.js - بيشتغل في خلفية منفصلة تماماً عن الصفحة

self.onmessage = function(e) {
    const url = e.data.url;

    Promise.all([
        fetch(url + '?action=getWorkers').then(r => r.json()),
        fetch(url + '?action=getRatings').then(r => r.json())
    ])
    .then(([wData, rData]) => {
        self.postMessage({
            success: true,
            workers: (wData.success && wData.workers) ? wData.workers : [],
            ratings: (rData.success && rData.ratings) ? rData.ratings : []
        });
    })
    .catch(() => {
        self.postMessage({ success: false });
    });
};

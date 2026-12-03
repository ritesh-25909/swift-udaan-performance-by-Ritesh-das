
'use strict';

/* =========================================================
   SWIFT UDAAN — WEIGHT PERFORMANCE
   VERSION 2026.12.03.4
========================================================= */

import {

    initializeGenerator

} from './app.js?v=2026120304';

/* =========================================================
   INDEPENDENT WEIGHT WORKSPACE
========================================================= */

function initializeWeightPerformance() {

    initializeGenerator({

        /*
         * All weight workspace HTML IDs
         * start with weight-.
         */

        prefix: 'weight-',

        /*
         * Include Wgt./Kgs. immediately
         * after the revenue column.
         */

        includeWeight: true,

        /*
         * Enable light green highlighting
         * for qualifying individual branches.
         *
         * NORTH, SOUTH, EAST, WEST and INDIA
         * are automatically excluded.
         */

        enableHighlight: true,

        /*
         * Independent PNG filenames.
         */

        fileSuffix: '_Weight',

        /*
         * Independent ZIP download.
         */

        zipName: 'SwiftCargo_Weight_Performance.zip'

    });

    console.info(

        'Weight Performance loaded:',

        '2026.12.03.4'

    );

}

/* =========================================================
   SAFE STARTUP
========================================================= */

if (document.readyState === 'loading') {

    document.addEventListener(

        'DOMContentLoaded',

        initializeWeightPerformance,

        { once: true }

    );

} else {

    initializeWeightPerformance();

}

<?php

use App\Http\Controllers\Api\AuthController;
use App\Http\Controllers\Api\EquipmentController;
use App\Http\Controllers\Api\MaintenanceController;
use App\Http\Controllers\Api\ReferenceController;
use App\Http\Controllers\Api\TransferController;
use Illuminate\Support\Facades\Route;

/*
|--------------------------------------------------------------------------
| API Routes — Gestão TI
|--------------------------------------------------------------------------
|
| v1 prefix, all protected by Sanctum except auth endpoints.
|
*/

Route::prefix('v1')->group(function () {

    // ── Public ─────────────────────────────────────────────────────────────
    Route::post('/auth/login',  [AuthController::class, 'login']);

    // ── Authenticated ───────────────────────────────────────────────────────
    Route::middleware('auth:sanctum')->group(function () {

        // Auth
        Route::post('/auth/logout', [AuthController::class, 'logout']);
        Route::get('/auth/me',      [AuthController::class, 'me']);

        // Reference data (read-only)
        Route::prefix('reference')->group(function () {
            Route::get('/sectors',           [ReferenceController::class, 'sectors']);
            Route::get('/manufacturers',     [ReferenceController::class, 'manufacturers']);
            Route::get('/situations',        [ReferenceController::class, 'situations']);
            Route::get('/type-equips',       [ReferenceController::class, 'typeEquips']);
            Route::get('/maintenance-types', [ReferenceController::class, 'maintenanceTypes']);
        });

        // Dashboard
        Route::get('/dashboard', [EquipmentController::class, 'dashboard']);

        // Equipments
        Route::apiResource('equipments', EquipmentController::class);

        // Transfers
        Route::apiResource('transfers', TransferController::class)->except(['destroy']);
        Route::post('/transfers/{id}/finalize', [TransferController::class, 'finalize']);

        // Maintenances
        Route::apiResource('maintenances', MaintenanceController::class);
        Route::post('/maintenances/{id}/complete', [MaintenanceController::class, 'complete']);
        Route::get('/maintenances-schedule',       [MaintenanceController::class, 'schedule']);
    });
});

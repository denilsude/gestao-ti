<?php

use App\Http\Controllers\Web\AuthController;
use App\Http\Controllers\Web\DashboardController;
use App\Http\Controllers\Web\DepartmentWebController;
use App\Http\Controllers\Web\EquipmentWebController;
use App\Http\Controllers\Web\MaintenanceWebController;
use App\Http\Controllers\Web\TransferWebController;
use App\Http\Controllers\Web\UserManagementController;
use Illuminate\Support\Facades\Route;

// ── Auth ──────────────────────────────────────────────────────────────────────
Route::get('/login',  [AuthController::class, 'showLogin'])->name('login');
Route::post('/login', [AuthController::class, 'login'])->name('login.post');
Route::post('/logout',[AuthController::class, 'logout'])->name('logout')->middleware('auth');

// ── Root redirect ─────────────────────────────────────────────────────────────
Route::get('/', fn() => redirect()->route('dashboard'));

// ── Protected ─────────────────────────────────────────────────────────────────
Route::middleware('auth')->group(function () {

    // Dashboard
    Route::get('/dashboard', [DashboardController::class, 'index'])->name('dashboard');

    // Equipamentos
    Route::resource('equipments', EquipmentWebController::class)
         ->except(['show']);

    // Localização (Transferências)
    Route::resource('transfers', TransferWebController::class)
         ->only(['index', 'create', 'store']);
    Route::post('/transfers/{id}/finalize', [TransferWebController::class, 'finalize'])
         ->name('transfers.finalize');

    // Manutenções
    Route::resource('maintenances', MaintenanceWebController::class)
         ->except(['show']);
    Route::post('/maintenances/{maintenance}/complete', [MaintenanceWebController::class, 'complete'])
         ->name('maintenances.complete');

    // Departamentos
    Route::resource('departments', DepartmentWebController::class)
         ->except(['show']);

    // Usuários
    Route::resource('users', UserManagementController::class)
         ->except(['show']);
});

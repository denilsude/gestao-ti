<?php

namespace App\Http\Controllers\Api;

use App\Http\Controllers\Controller;
use App\Models\Manufacturer;
use App\Models\Sector;
use App\Models\Situation;
use App\Models\TypeEquip;
use App\Models\MaintenanceType;
use Illuminate\Http\JsonResponse;

class ReferenceController extends Controller
{
    public function sectors(): JsonResponse
    {
        return response()->json(Sector::active()->orderBy('name')->get(['id', 'name', 'description', 'location']));
    }

    public function manufacturers(): JsonResponse
    {
        return response()->json(Manufacturer::active()->orderBy('name')->get(['id', 'name', 'website']));
    }

    public function situations(): JsonResponse
    {
        return response()->json(Situation::active()->orderBy('name')->get(['id', 'name', 'color']));
    }

    public function typeEquips(): JsonResponse
    {
        return response()->json(TypeEquip::active()->orderBy('name')->get(['id', 'name', 'icon']));
    }

    public function maintenanceTypes(): JsonResponse
    {
        return response()->json(MaintenanceType::where('active', true)->orderBy('name')->get(['id', 'name', 'description', 'interval_days']));
    }
}

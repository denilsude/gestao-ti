<?php

namespace App\Http\Controllers\Web;

use App\Http\Controllers\Controller;
use App\Models\Equipment;
use App\Models\Maintenance;
use App\Models\Sector;
use App\Models\Situation;
use Carbon\Carbon;

class DashboardController extends Controller
{
    public function index()
    {
        // Stats
        $total = Equipment::count();

        $bySituation = \DB::table('equipments')
            ->join('situations', 'situations.id', '=', 'equipments.situation_id')
            ->selectRaw('situations.name, situations.color, COUNT(*) as total')
            ->groupBy('situations.id', 'situations.name', 'situations.color')
            ->get();

        $bySector = \DB::table('transfers')
            ->join('sectors', 'sectors.id', '=', 'transfers.sector_id')
            ->selectRaw('sectors.name, COUNT(DISTINCT transfers.equipment_id) as total')
            ->where('transfers.status', 'active')
            ->groupBy('sectors.id', 'sectors.name')
            ->get();

        $operational = Equipment::whereHas('situation', fn($q) => $q->where('name', 'like', '%Operacional%'))->count();
        $inMaint     = Equipment::whereHas('situation', fn($q) => $q->where('name', 'like', '%Manutenção%'))->count();
        $inactive    = max(0, $total - $operational - $inMaint);

        $stats = [
            'total'          => $total,
            'operational'    => $operational,
            'in_maintenance' => $inMaint,
            'inactive'       => $inactive,
            'by_situation'   => $bySituation,
            'by_sector'      => $bySector,
        ];

        // Maintenance schedule
        $today = Carbon::today();
        $overdue  = Maintenance::with(['equipment', 'maintenanceType'])
            ->where('status', 'scheduled')
            ->where('scheduled_date', '<', $today)
            ->orderBy('scheduled_date')
            ->get();

        $upcoming = Maintenance::with(['equipment', 'maintenanceType'])
            ->where('status', 'scheduled')
            ->whereBetween('scheduled_date', [$today, $today->copy()->addDays(30)])
            ->orderBy('scheduled_date')
            ->get();

        $schedule = compact('overdue', 'upcoming');

        return view('dashboard.index', compact('stats', 'schedule'));
    }
}

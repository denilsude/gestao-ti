<?php

namespace App\Http\Controllers\Web;

use App\Http\Controllers\Controller;
use App\Models\Equipment;
use App\Models\Maintenance;
use App\Models\MaintenanceType;
use App\Models\User;
use App\Services\MaintenanceService;
use Illuminate\Http\Request;

class MaintenanceWebController extends Controller
{
    public function __construct(private MaintenanceService $service) {}

    public function index()
    {
        $maintenances = Maintenance::with(['equipment', 'maintenanceType', 'technicianUser'])
            ->orderByDesc('scheduled_date')
            ->paginate(15);

        $schedule = $this->service->schedule();

        return view('maintenances.index', compact('maintenances', 'schedule'));
    }

    public function create()
    {
        return view('maintenances.form', [
            'maintenance'      => null,
            'equipments'       => Equipment::orderBy('specifications')->get(),
            'maintenanceTypes' => MaintenanceType::where('active', true)->orderBy('name')->get(),
            'internalUsers'    => User::where('status', true)->orderBy('name')->get(),
        ]);
    }

    public function store(Request $request)
    {
        $rules = [
            'equipment_id'        => 'required|exists:equipments,id',
            'maintenance_type_id' => 'required|exists:maintenance_types,id',
            'technician_type'     => 'required|in:interno,externo',
            'cost'                => 'nullable|numeric|min:0',
            'scheduled_date'      => 'required|date',
            'notes'               => 'nullable|string',
        ];

        if ($request->technician_type === 'interno') {
            $rules['technician_user_id'] = 'required|exists:users,id';
        } else {
            $rules['technician']      = 'nullable|string|max:150';
            $rules['company_service'] = 'nullable|string|max:150';
        }

        $data = $request->validate($rules);
        $data['status']     = 'agendada';
        $data['created_by'] = auth()->id();

        // Limpa campos irrelevantes conforme tipo
        if ($data['technician_type'] === 'interno') {
            $data['technician']      = null;
            $data['company_service'] = null;
        } else {
            $data['technician_user_id'] = null;
        }

        Maintenance::create($data);

        return redirect()->route('maintenances.index')->with('success', 'Manutenção agendada com sucesso!');
    }

    public function edit(Maintenance $maintenance)
    {
        return view('maintenances.form', [
            'maintenance'      => $maintenance,
            'equipments'       => Equipment::orderBy('specifications')->get(),
            'maintenanceTypes' => MaintenanceType::where('active', true)->orderBy('name')->get(),
            'internalUsers'    => User::where('status', true)->orderBy('name')->get(),
        ]);
    }

    public function update(Request $request, Maintenance $maintenance)
    {
        $rules = [
            'equipment_id'        => 'required|exists:equipments,id',
            'maintenance_type_id' => 'required|exists:maintenance_types,id',
            'technician_type'     => 'required|in:interno,externo',
            'cost'                => 'nullable|numeric|min:0',
            'scheduled_date'      => 'required|date',
            'notes'               => 'nullable|string',
        ];

        if ($request->technician_type === 'interno') {
            $rules['technician_user_id'] = 'required|exists:users,id';
        } else {
            $rules['technician']      = 'nullable|string|max:150';
            $rules['company_service'] = 'nullable|string|max:150';
        }

        $data = $request->validate($rules);
        $data['updated_by'] = auth()->id();

        if ($data['technician_type'] === 'interno') {
            $data['technician']      = null;
            $data['company_service'] = null;
        } else {
            $data['technician_user_id'] = null;
        }

        $maintenance->update($data);

        return redirect()->route('maintenances.index')->with('success', 'Manutenção atualizada com sucesso!');
    }

    public function complete(Maintenance $maintenance)
    {
        $maintenance->update([
            'status'         => 'concluida',
            'completed_date' => now(),
        ]);

        return redirect()->route('maintenances.index')->with('success', 'Manutenção concluída!');
    }

    public function destroy(Maintenance $maintenance)
    {
        $maintenance->delete();
        return redirect()->route('maintenances.index')->with('success', 'Manutenção excluída.');
    }
}

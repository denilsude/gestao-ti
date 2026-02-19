<?php

namespace App\Http\Controllers\Api;

use App\Http\Controllers\Controller;
use App\Http\Requests\StoreMaintenanceRequest;
use App\Http\Resources\MaintenanceResource;
use App\Services\MaintenanceService;
use Illuminate\Http\JsonResponse;
use Illuminate\Http\Request;
use Illuminate\Http\Resources\Json\AnonymousResourceCollection;

class MaintenanceController extends Controller
{
    public function __construct(
        private readonly MaintenanceService $service,
    ) {}

    public function index(Request $request): AnonymousResourceCollection
    {
        $maintenances = $this->service->list($request->only(['equipment_id', 'status', 'maintenance_type_id', 'per_page']));
        return MaintenanceResource::collection($maintenances);
    }

    public function store(StoreMaintenanceRequest $request): JsonResponse
    {
        $maintenance = $this->service->create($request->validated(), $request->user()->id);
        return (new MaintenanceResource($maintenance))
            ->response()
            ->setStatusCode(201);
    }

    public function show(int $id): MaintenanceResource
    {
        return new MaintenanceResource($this->service->findById($id));
    }

    public function update(StoreMaintenanceRequest $request, int $id): MaintenanceResource
    {
        $maintenance = $this->service->update($id, $request->validated(), $request->user()->id);
        return new MaintenanceResource($maintenance);
    }

    public function complete(Request $request, int $id): JsonResponse
    {
        $request->validate([
            'completed_date' => ['required', 'date'],
            'cost'           => ['nullable', 'numeric', 'min:0'],
        ]);

        $this->service->complete($id, $request->completed_date, $request->cost, $request->user()->id);
        return response()->json(['message' => 'Manutenção marcada como concluída.']);
    }

    public function destroy(int $id): JsonResponse
    {
        $this->service->delete($id);
        return response()->json(['message' => 'Manutenção excluída com sucesso.']);
    }

    public function schedule(): JsonResponse
    {
        return response()->json([
            'success' => true,
            'data'    => $this->service->schedule(),
        ]);
    }
}

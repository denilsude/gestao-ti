<?php

namespace App\Http\Controllers\Api;

use App\Http\Controllers\Controller;
use App\Http\Requests\StoreEquipmentRequest;
use App\Http\Requests\UpdateEquipmentRequest;
use App\Http\Resources\EquipmentResource;
use App\Services\EquipmentService;
use Illuminate\Http\JsonResponse;
use Illuminate\Http\Request;
use Illuminate\Http\Resources\Json\AnonymousResourceCollection;

class EquipmentController extends Controller
{
    public function __construct(
        private readonly EquipmentService $service,
    ) {}

    public function index(Request $request): AnonymousResourceCollection
    {
        $equipments = $this->service->list($request->only([
            'tombo', 'specifications', 'types_equip_id',
            'manufacturer_id', 'situation_id', 'transferred', 'per_page',
        ]));

        return EquipmentResource::collection($equipments);
    }

    public function store(StoreEquipmentRequest $request): JsonResponse
    {
        $equipment = $this->service->create($request->validated(), $request->user()->id);
        return (new EquipmentResource($equipment))
            ->response()
            ->setStatusCode(201);
    }

    public function show(int $id): EquipmentResource
    {
        return new EquipmentResource($this->service->findById($id));
    }

    public function update(UpdateEquipmentRequest $request, int $id): EquipmentResource
    {
        $equipment = $this->service->update($id, $request->validated(), $request->user()->id);
        return new EquipmentResource($equipment);
    }

    public function destroy(Request $request, int $id): JsonResponse
    {
        $this->service->delete($id);
        return response()->json(['message' => 'Equipamento excluído com sucesso.']);
    }

    public function dashboard(): JsonResponse
    {
        return response()->json([
            'success' => true,
            'data'    => $this->service->dashboardStats(),
        ]);
    }
}

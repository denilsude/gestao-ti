<?php

namespace App\Http\Controllers\Api;

use App\Http\Controllers\Controller;
use App\Http\Requests\StoreTransferRequest;
use App\Http\Resources\TransferResource;
use App\Services\TransferService;
use Illuminate\Http\JsonResponse;
use Illuminate\Http\Request;
use Illuminate\Http\Resources\Json\AnonymousResourceCollection;

class TransferController extends Controller
{
    public function __construct(
        private readonly TransferService $service,
    ) {}

    public function index(Request $request): AnonymousResourceCollection
    {
        $transfers = $this->service->list($request->only(['sector_id', 'responsible_user', 'per_page']));
        return TransferResource::collection($transfers);
    }

    public function store(StoreTransferRequest $request): JsonResponse
    {
        $transfer = $this->service->create($request->validated(), $request->user()->id);
        return (new TransferResource($transfer))
            ->response()
            ->setStatusCode(201);
    }

    public function show(int $id): TransferResource
    {
        return new TransferResource($this->service->findById($id));
    }

    public function update(StoreTransferRequest $request, int $id): TransferResource
    {
        $transfer = $this->service->update($id, $request->validated(), $request->user()->id);
        return new TransferResource($transfer);
    }

    public function finalize(Request $request, int $id): JsonResponse
    {
        $this->service->finalize($id, $request->user()->id);
        return response()->json(['message' => 'Transferência finalizada e arquivada no histórico.']);
    }
}

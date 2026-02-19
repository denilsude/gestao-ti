<?php

namespace App\Domain\Equipment\Repositories;

use App\Domain\Equipment\Entities\Transfer;
use Illuminate\Pagination\LengthAwarePaginator;

interface TransferRepositoryInterface
{
    public function all(array $filters = []): LengthAwarePaginator;
    public function findById(int $id): ?Transfer;
    public function findByEquipmentId(int $equipmentId): ?Transfer;
    public function create(Transfer $transfer): Transfer;
    public function update(int $id, Transfer $transfer): Transfer;
    public function finalize(int $id, int $userId): bool;
    public function recentlyAdded(int $limit = 5): array;
    public function countBySector(): array;
}

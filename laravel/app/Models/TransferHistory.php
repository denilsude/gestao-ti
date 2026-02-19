<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsTo;

class TransferHistory extends Model
{
    protected $table = 'transfer_historys';
    public $timestamps = false;

    protected $fillable = [
        'equipment_id',
        'sector_id',
        'user_id',
        'notes',
        'transferred_at',
        'finalized_at',
        'finalized_by',
    ];

    protected $casts = [
        'transferred_at' => 'datetime',
        'finalized_at'   => 'datetime',
        'created_at'     => 'datetime',
    ];

    public function equipment(): BelongsTo
    {
        return $this->belongsTo(Equipment::class);
    }

    public function sector(): BelongsTo
    {
        return $this->belongsTo(Sector::class);
    }

    public function user(): BelongsTo
    {
        return $this->belongsTo(User::class, 'user_id');
    }

    public function finalizedBy(): BelongsTo
    {
        return $this->belongsTo(User::class, 'finalized_by');
    }
}
